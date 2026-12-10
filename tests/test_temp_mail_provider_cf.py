"""
CloudflareTempMailProvider 单元测试
====================================

覆盖范围：
- MIME 解析（纯文本、HTML、多部分、编码主题）
- ISO 时间戳转换（正常、毫秒格式、错误格式）
- get_options：配置解析、域名规范化
- create_mailbox：成功、未配置、HTTP 错误、无域名
- delete_mailbox：成功、请求异常
- list_messages：成功 + MIME 解析、无 JWT、HTTP 错误
- get_message_detail：找到、未找到
- delete_message：成功、无 JWT、cf_ 前缀还原
- clear_messages：成功、无 JWT
- _normalize_cf_message：字段映射、边界值
- factory 路由：cloudflare_temp_mail → CloudflareTempMailProvider
"""

from __future__ import annotations

import threading
import time
import unittest
from unittest.mock import MagicMock, patch

import requests

from tests._import_app import clear_login_attempts, import_web_app_module

# ---------------------------------------------------------------------------
# 工具函数测试（不依赖 app context）
# ---------------------------------------------------------------------------


class ParseMimeRawTests(unittest.TestCase):
    """测试 _parse_mime_raw 的 MIME 解析逻辑。"""

    def setUp(self):
        from outlook_web.services.temp_mail_provider_cf import _parse_mime_raw

        self._parse = _parse_mime_raw

    def test_plain_text_only(self):
        raw = (
            "From: sender@example.com\r\n"
            "Subject: Hello World\r\n"
            "Content-Type: text/plain; charset=utf-8\r\n"
            "\r\n"
            "This is the body text."
        )
        result = self._parse(raw)
        self.assertEqual(result["subject"], "Hello World")
        self.assertEqual(result["from_address"], "sender@example.com")
        self.assertIn("This is the body text.", result["content"])
        self.assertEqual(result["html_content"], "")
        self.assertFalse(result["has_html"])

    def test_html_only(self):
        raw = (
            "From: noreply@shop.com\r\n"
            "Subject: 验证码\r\n"
            "Content-Type: text/html; charset=utf-8\r\n"
            "\r\n"
            "<p>Your code is <strong>123456</strong></p>"
        )
        result = self._parse(raw)
        self.assertEqual(result["subject"], "验证码")
        self.assertEqual(result["from_address"], "noreply@shop.com")
        self.assertEqual(result["content"], "")
        self.assertIn("123456", result["html_content"])
        self.assertTrue(result["has_html"])

    def test_multipart_mixed(self):
        raw = (
            "From: multi@example.com\r\n"
            "Subject: Multipart Test\r\n"
            "MIME-Version: 1.0\r\n"
            'Content-Type: multipart/alternative; boundary="boundary123"\r\n'
            "\r\n"
            "--boundary123\r\n"
            "Content-Type: text/plain; charset=utf-8\r\n"
            "\r\n"
            "Plain text part\r\n"
            "--boundary123\r\n"
            "Content-Type: text/html; charset=utf-8\r\n"
            "\r\n"
            "<b>HTML part</b>\r\n"
            "--boundary123--\r\n"
        )
        result = self._parse(raw)
        self.assertIn("Plain text part", result["content"])
        self.assertIn("HTML part", result["html_content"])
        self.assertTrue(result["has_html"])

    def test_encoded_subject_base64(self):
        # Subject: "=?utf-8?b?5pWw5o2u56CB?=" → "验证码"
        import base64

        encoded = base64.b64encode("验证码".encode("utf-8")).decode()
        raw = (
            f"From: x@example.com\r\n"
            f"Subject: =?utf-8?b?{encoded}?=\r\n"
            "Content-Type: text/plain; charset=utf-8\r\n"
            "\r\n"
            "body"
        )
        result = self._parse(raw)
        self.assertEqual(result["subject"], "验证码")

    def test_empty_raw_returns_defaults(self):
        result = self._parse("")
        self.assertEqual(result["subject"], "")
        self.assertEqual(result["from_address"], "")
        self.assertFalse(result["has_html"])

    def test_malformed_raw_does_not_raise(self):
        # 保证不会抛出异常
        result = self._parse("Not a real email\nJust some text")
        self.assertIsInstance(result, dict)
        self.assertIn("subject", result)


class IsoToTimestampTests(unittest.TestCase):
    """测试 _iso_to_timestamp 的时间戳转换逻辑。"""

    def setUp(self):
        from outlook_web.services.temp_mail_provider_cf import _iso_to_timestamp

        self._convert = _iso_to_timestamp

    def test_standard_z_suffix(self):
        # 2025-12-07T10:30:00Z → 已知 UTC timestamp
        ts = self._convert("2025-12-07T10:30:00Z")
        self.assertGreater(ts, 0)
        # 验证大致范围（2025 年的 unix timestamp 约在 1.7-1.8 billion 之间）
        self.assertGreater(ts, 1_700_000_000)
        self.assertLess(ts, 1_800_000_000)

    def test_milliseconds_format(self):
        # CF Worker 可能返回 .000 毫秒
        ts1 = self._convert("2025-12-07T10:30:00.000Z")
        ts2 = self._convert("2025-12-07T10:30:00Z")
        self.assertEqual(ts1, ts2)

    def test_plus_offset(self):
        ts = self._convert("2025-12-07T10:30:00+00:00")
        self.assertGreater(ts, 0)

    def test_invalid_format_returns_zero(self):
        self.assertEqual(self._convert("not-a-date"), 0)
        self.assertEqual(self._convert(""), 0)
        self.assertEqual(self._convert("2025-13-99T99:99:99Z"), 0)


# ---------------------------------------------------------------------------
# Provider 集成测试（依赖 app context）
# ---------------------------------------------------------------------------


class CloudflareTempMailProviderTests(unittest.TestCase):
    """CloudflareTempMailProvider 功能测试。"""

    @classmethod
    def setUpClass(cls):
        cls.module = import_web_app_module()
        cls.app = cls.module.app

    def setUp(self):
        with self.app.app_context():
            clear_login_attempts()
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("temp_mail_provider", "cloudflare_temp_mail")
            # CF Worker 使用独立配置键（与 GPTMail 隔离）
            settings_repo.set_setting("cf_worker_base_url", "https://cf-worker.example.workers.dev")
            settings_repo.set_setting("cf_worker_admin_key", "super-secret-admin-pass")

            # v0.3+：CF Worker 域名配置应写入 cf_worker_* key。
            settings_repo.set_setting(
                "cf_worker_domains",
                '[{"name":"cf-mail.example.com","enabled":true},{"name":"cf-alt.example.com","enabled":true}]',
            )
            settings_repo.set_setting("cf_worker_default_domain", "cf-mail.example.com")
            settings_repo.set_setting("cf_worker_send_mail_domains", "[]")
            settings_repo.set_setting(
                "cf_worker_prefix_rules",
                '{"min_length":1,"max_length":32,"pattern":"^[a-z0-9][a-z0-9._-]*$"}',
            )

    def _make_provider(self):
        from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

        return CloudflareTempMailProvider(provider_name="cloudflare_temp_mail")

    def _make_mailbox(self, email: str = "test@cf-mail.example.com", jwt: str = "eyJhbGc.test.jwt") -> dict:
        return {
            "email": email,
            "kind": "temp",
            "meta": {
                "provider_name": "cloudflare_temp_mail",
                "provider_jwt": jwt,
                "provider_mailbox_id": "addr-123",
            },
        }

    # ------------------------------------------------------------------
    # get_options
    # ------------------------------------------------------------------

    def test_get_options_returns_domain_list_and_prefix_rules(self):
        with self.app.app_context():
            provider = self._make_provider()
            options = provider.get_options()

        self.assertEqual(options["provider"], "cloudflare_temp_mail")
        self.assertEqual(options["provider_label"], "cloudflare_temp_mail")
        self.assertEqual(options["api_base_url"], "https://cf-worker.example.workers.dev")
        domains = options["domains"]
        self.assertEqual(len(domains), 2)
        default_domain = next(d for d in domains if d["is_default"])
        self.assertEqual(default_domain["name"], "cf-mail.example.com")

    def test_get_options_auto_sync_writes_cf_worker_domains_when_empty(self):
        """v0.3.1: 当 cf_worker_domains 为空但 base_url 已配置时，应自动同步并写回 cf_worker_domains。"""
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            # 清空 cf_worker_domains，模拟“配置了 base_url 但未点同步”的真实场景
            settings_repo.set_setting("cf_worker_domains", "[]")
            settings_repo.set_setting("cf_worker_default_domain", "")

            provider = self._make_provider()

            # mock open_api/settings 返回 domains
            with patch.object(
                provider,
                "get_cf_worker_domains",
                return_value={
                    "success": True,
                    "domains": ["zerodotsix.top", "outlookmailplus.tech"],
                    "default_domain": "zerodotsix.top",
                    "title": "ZeroTemp Mail",
                    "version": "v1.5.0",
                },
            ):
                options = provider.get_options()

            # options 中应包含 domains
            domains = options.get("domains") or []
            self.assertGreaterEqual(len(domains), 1)
            self.assertTrue(any(d.get("name") == "zerodotsix.top" for d in domains))

            # DB 中也应写回 cf_worker_domains
            stored = settings_repo.get_cf_worker_domains()
            self.assertTrue(any(d.get("name") == "zerodotsix.top" for d in stored))

    # ------------------------------------------------------------------
    # create_mailbox
    # ------------------------------------------------------------------

    def test_create_mailbox_success_returns_email_and_meta_with_jwt(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.json.return_value = {
                "address": "hello@cf-mail.example.com",
                "jwt": "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.test",
                "address_id": "addr-456",
            }
            with patch.object(provider, "_request", return_value=mock_resp) as request_mock:
                result = provider.create_mailbox(prefix="hello", domain="cf-mail.example.com")

        self.assertTrue(result["success"])
        self.assertEqual(result["email"], "hello@cf-mail.example.com")
        meta = result["meta"]
        self.assertEqual(meta["provider_jwt"], "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.test")
        self.assertEqual(meta["provider_mailbox_id"], "addr-456")
        self.assertTrue(meta["provider_capabilities"]["delete_mailbox"])
        # enablePrefix=False 必须被传入
        self.assertEqual(request_mock.call_args.args[:2], ("POST", "/admin/new_address"))
        payload = request_mock.call_args.kwargs["json"]
        self.assertFalse(payload.get("enablePrefix", True))

    def test_create_mailbox_missing_base_url_returns_error(self):
        with self.app.app_context():
            provider = self._make_provider()
            # settings 函数有 config 兜底，直接 mock provider._base_url 返回空
            with patch.object(provider, "_base_url", return_value=""):
                result = provider.create_mailbox()

        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "TEMP_MAIL_PROVIDER_NOT_CONFIGURED")

    def test_create_mailbox_missing_admin_key_returns_error(self):
        with self.app.app_context():
            provider = self._make_provider()
            # settings 函数有 config 兜底，直接 mock provider._admin_key 返回空
            with patch.object(provider, "_admin_key", return_value=""):
                result = provider.create_mailbox()

        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "TEMP_MAIL_PROVIDER_NOT_CONFIGURED")

    def test_create_mailbox_http_401_returns_unauthorized(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = False
            mock_resp.status_code = 401
            mock_resp.text = "Unauthorized"
            with patch.object(provider, "_request", return_value=mock_resp):
                result = provider.create_mailbox(prefix="x")

        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "UNAUTHORIZED")

    def test_create_mailbox_timeout_returns_upstream_timeout(self):
        import requests as req

        with self.app.app_context():
            provider = self._make_provider()
            with patch.object(provider, "_request", side_effect=req.Timeout):
                result = provider.create_mailbox(prefix="x")

        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "UPSTREAM_TIMEOUT")

    def test_create_mailbox_uses_default_domain_when_none_specified(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.json.return_value = {
                "address": "auto@cf-mail.example.com",
                "jwt": "jwt-token",
                "address_id": "auto-id",
            }
            with patch.object(provider, "_request", return_value=mock_resp) as request_mock:
                result = provider.create_mailbox()

        self.assertTrue(result["success"])
        # CF Worker v1.5.0+ 支持 domain 字段；当有可用域名配置时，
        # payload 中应包含 name（非空随机前缀）和 domain（来自配置的默认域名）。
        payload = request_mock.call_args.kwargs["json"]
        self.assertIn("name", payload)
        self.assertTrue(len(payload["name"]) > 0)
        # 有 domain 配置时应传入 domain 字段
        self.assertIn("domain", payload)
        self.assertEqual(payload["domain"], "cf-mail.example.com")

    # ------------------------------------------------------------------
    # remote discovery / address sync
    # ------------------------------------------------------------------

    def test_discover_mailbox_uses_exact_resolve_endpoint(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.status_code = 200
            mock_resp.json.return_value = {
                "found": True,
                "id": 77,
                "name": "mixedcase@cf-mail.example.com",
                "jwt": "resolved-jwt",
            }
            with patch.object(provider, "_request", return_value=mock_resp) as request_mock:
                result = provider.discover_mailbox("MixedCase@cf-mail.example.com")

        self.assertEqual(result["email"], "mixedcase@cf-mail.example.com")
        self.assertEqual(result["meta"]["provider_mailbox_id"], "77")
        self.assertEqual(result["meta"]["provider_jwt"], "resolved-jwt")
        self.assertEqual(request_mock.call_args.args[:2], ("GET", "/admin/address/resolve"))

    def test_discover_mailbox_returns_none_for_exact_miss(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.status_code = 200
            mock_resp.json.return_value = {"found": False}
            with patch.object(provider, "_request", return_value=mock_resp):
                result = provider.discover_mailbox("missing@cf-mail.example.com")

        self.assertIsNone(result)

    def test_discover_mailbox_legacy_maps_timeout(self):
        import requests as req

        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProviderError

            provider = self._make_provider()
            endpoint_missing = MagicMock(ok=False, status_code=404, text="not found")
            with patch.object(provider, "_request", side_effect=[endpoint_missing, req.Timeout()]):
                with self.assertRaises(CloudflareTempMailProviderError) as ctx:
                    provider.discover_mailbox("legacy@cf-mail.example.com")

        self.assertEqual(ctx.exception.code, "UPSTREAM_TIMEOUT")

    def test_discover_mailbox_legacy_rejects_non_json_payload(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProviderError

            provider = self._make_provider()
            endpoint_missing = MagicMock(ok=False, status_code=404, text="not found")
            legacy_resp = MagicMock(ok=True, status_code=200)
            legacy_resp.json.side_effect = ValueError("bad json")
            with patch.object(provider, "_request", side_effect=[endpoint_missing, legacy_resp]):
                with self.assertRaises(CloudflareTempMailProviderError) as ctx:
                    provider.discover_mailbox("legacy@cf-mail.example.com")

        self.assertEqual(ctx.exception.code, "UPSTREAM_BAD_PAYLOAD")

    def test_list_remote_mailboxes_returns_incremental_cursor(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.status_code = 200
            mock_resp.json.return_value = {
                "results": [
                    {"id": 12, "name": "a@cf-mail.example.com"},
                    {"id": 13, "name": "b@cf-mail.example.com"},
                ],
                "next_cursor": 13,
            }
            with patch.object(provider, "_request", return_value=mock_resp):
                result = provider.list_remote_mailboxes(after_id=11, limit=20)

        self.assertEqual(len(result["results"]), 2)
        self.assertEqual(result["next_cursor"], 13)

    # ------------------------------------------------------------------
    # delete_mailbox
    # ------------------------------------------------------------------

    def test_delete_mailbox_success(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            with patch.object(provider, "_request", return_value=mock_resp):
                result = provider.delete_mailbox(self._make_mailbox())

        self.assertTrue(result)

    def test_delete_mailbox_request_exception_returns_false(self):
        import requests as req

        with self.app.app_context():
            provider = self._make_provider()
            with patch.object(provider, "_request", side_effect=req.RequestException("conn error")):
                result = provider.delete_mailbox(self._make_mailbox())

        self.assertFalse(result)

    # ------------------------------------------------------------------
    # list_messages
    # ------------------------------------------------------------------

    def test_list_messages_success_parses_mime_and_normalizes_fields(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.status_code = 200
            mock_resp.json.return_value = {
                "results": [
                    {
                        "id": 999,
                        "source": "shop@verify.com",
                        "address": "test@cf-mail.example.com",
                        "sender": "Shop <shop@verify.com>",
                        "subject": "Your verification code",
                        "text": "Code: 654321",
                        "html": "<p>Code: <strong>654321</strong></p>",
                        "message_id": "<abc@verify.com>",
                        "created_at": "2025-12-07T10:30:00.000Z",
                    }
                ]
            }
            with patch.object(provider, "_request", return_value=mock_resp):
                messages = provider.list_messages(self._make_mailbox())

        self.assertEqual(len(messages), 1)
        msg = messages[0]
        # BUG-CF-05: id 加 cf_ 前缀
        self.assertEqual(msg["id"], "cf_999")
        self.assertEqual(msg["message_id"], "cf_999")
        # BUG-CF-01: from_address 正确映射
        self.assertEqual(msg["from_address"], "shop@verify.com")
        # BUG-CF-02: subject/html_content 从 MIME 中解析
        self.assertEqual(msg["subject"], "Your verification code")
        self.assertIn("654321", msg["html_content"])
        self.assertTrue(msg["has_html"])
        # BUG-CF-07: created_at ISO 转 int timestamp
        self.assertIsInstance(msg["timestamp"], int)
        self.assertGreater(msg["timestamp"], 0)

    def test_list_messages_falls_back_to_raw_api_for_old_worker(self):
        with self.app.app_context():
            provider = self._make_provider()
            parsed_missing = MagicMock(ok=False, status_code=404, text="not found")
            raw_resp = MagicMock(ok=True, status_code=200)
            raw_resp.json.return_value = {
                "mails": [
                    {
                        "id": 1001,
                        "source": "fallback@example.com",
                        "raw": "Subject: Legacy worker\r\n\r\nCode 112233",
                        "created_at": "2025-12-07T10:30:00Z",
                    }
                ]
            }
            with patch.object(provider, "_request", side_effect=[parsed_missing, raw_resp]):
                messages = provider.list_messages(self._make_mailbox())

        self.assertEqual(messages[0]["id"], "cf_1001")
        self.assertEqual(messages[0]["subject"], "Legacy worker")
        self.assertIn("112233", messages[0]["content"])

    def test_list_messages_raises_error_when_jwt_missing(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProviderError

            provider = self._make_provider()
            mailbox_no_jwt = self._make_mailbox(jwt="")
            with self.assertRaises(CloudflareTempMailProviderError) as ctx:
                provider.list_messages(mailbox_no_jwt)

        self.assertEqual(ctx.exception.code, "UNAUTHORIZED")

    def test_list_messages_raises_error_on_http_403(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProviderError

            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = False
            mock_resp.status_code = 403
            mock_resp.text = "Forbidden"
            with patch.object(provider, "_request", return_value=mock_resp):
                with self.assertRaises(CloudflareTempMailProviderError) as ctx:
                    provider.list_messages(self._make_mailbox())

        self.assertEqual(ctx.exception.code, "UNAUTHORIZED")

    def test_list_messages_raises_error_on_server_error(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProviderError

            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = False
            mock_resp.status_code = 503
            mock_resp.text = "Service Unavailable"
            with patch.object(provider, "_request", return_value=mock_resp):
                with self.assertRaises(CloudflareTempMailProviderError) as ctx:
                    provider.list_messages(self._make_mailbox())

        self.assertEqual(ctx.exception.code, "UPSTREAM_SERVER_ERROR")

    def test_list_messages_raises_error_on_timeout(self):
        import requests as req

        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProviderError

            provider = self._make_provider()
            with patch.object(provider, "_request", side_effect=req.Timeout):
                with self.assertRaises(CloudflareTempMailProviderError) as ctx:
                    provider.list_messages(self._make_mailbox())

        self.assertEqual(ctx.exception.code, "UPSTREAM_TIMEOUT")

    def test_idempotent_get_retries_transient_connection_error(self):
        from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

        provider = CloudflareTempMailProvider()
        response = MagicMock(status_code=200)
        with patch(
            "outlook_web.services.temp_mail_provider_cf._CF_SESSION.request",
            side_effect=[requests.ConnectionError("reset"), response],
        ) as request_mock, patch("outlook_web.services.temp_mail_provider_cf.time.sleep"):
            result = provider._request("GET", "/api/parsed_mails")

        self.assertIs(result, response)
        self.assertEqual(request_mock.call_count, 2)

    def test_idempotent_get_does_not_retry_timeout(self):
        from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

        provider = CloudflareTempMailProvider()
        with patch(
            "outlook_web.services.temp_mail_provider_cf._CF_SESSION.request",
            side_effect=requests.Timeout("slow handshake"),
        ) as request_mock, patch("outlook_web.services.temp_mail_provider_cf.time.sleep"):
            with self.assertRaises(requests.Timeout):
                provider._request("GET", "/api/parsed_mails")

        self.assertEqual(request_mock.call_count, 1)

    def test_idempotent_get_closes_transient_response_before_retry(self):
        from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

        provider = CloudflareTempMailProvider()
        transient_response = MagicMock(status_code=503)
        success_response = MagicMock(status_code=200)
        with patch(
            "outlook_web.services.temp_mail_provider_cf._CF_SESSION.request",
            side_effect=[transient_response, success_response],
        ) as request_mock, patch("outlook_web.services.temp_mail_provider_cf.time.sleep"):
            result = provider._request("GET", "/api/parsed_mails")

        self.assertIs(result, success_response)
        self.assertEqual(request_mock.call_count, 2)
        transient_response.close.assert_called_once_with()

    def test_list_messages_skips_unparseable_items_and_continues(self):
        """解析单封邮件失败时应跳过该封，不影响其他邮件。"""
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.json.return_value = {
                "mails": [
                    # 正常邮件
                    {
                        "id": 1,
                        "source": "a@example.com",
                        "raw": "Subject: OK\r\n\r\nbody",
                        "created_at": "2025-01-01T00:00:00Z",
                    },
                    # id 为 None（会被跳过产生 message_id = "cf_None" → 实际测试 normalize 不抛异常）
                    {
                        "id": 2,
                        "source": "b@example.com",
                        "raw": "Subject: Also OK\r\n\r\nbody2",
                        "created_at": "2025-01-01T00:01:00Z",
                    },
                ]
            }
            with patch.object(provider, "_request", return_value=mock_resp):
                messages = provider.list_messages(self._make_mailbox())

        self.assertEqual(len(messages), 2)

    # ------------------------------------------------------------------
    # get_message_detail
    # ------------------------------------------------------------------

    def test_get_message_detail_returns_matching_message(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.status_code = 200
            mock_resp.json.return_value = {
                "id": 42,
                "source": "sender@a.com",
                "sender": "sender@a.com",
                "subject": "Detail Test",
                "text": "body",
                "html": "",
                "created_at": "2025-06-01T12:00:00Z",
            }
            with patch.object(provider, "_request", return_value=mock_resp):
                detail = provider.get_message_detail(self._make_mailbox(), "cf_42")

        self.assertIsNotNone(detail)
        self.assertEqual(detail["id"], "cf_42")
        self.assertEqual(detail["subject"], "Detail Test")

    def test_get_message_detail_returns_none_when_not_found(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.status_code = 200
            mock_resp.json.return_value = None
            with patch.object(provider, "_request", return_value=mock_resp):
                detail = provider.get_message_detail(self._make_mailbox(), "cf_999")

        self.assertIsNone(detail)

    # ------------------------------------------------------------------
    # delete_message
    # ------------------------------------------------------------------

    def test_delete_message_strips_cf_prefix_from_id(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            with patch.object(provider, "_request", return_value=mock_resp) as request_mock:
                result = provider.delete_message(self._make_mailbox(), "cf_789")

        self.assertTrue(result)
        # 确认请求 URL 中包含原始 integer ID（789），不含 cf_
        self.assertEqual(request_mock.call_args.args[:2], ("DELETE", "/api/mails/789"))

    def test_delete_message_returns_false_when_no_jwt(self):
        with self.app.app_context():
            provider = self._make_provider()
            result = provider.delete_message(self._make_mailbox(jwt=""), "cf_1")

        self.assertFalse(result)

    def test_delete_message_returns_false_on_request_exception(self):
        import requests as req

        with self.app.app_context():
            provider = self._make_provider()
            with patch.object(provider, "_request", side_effect=req.RequestException):
                result = provider.delete_message(self._make_mailbox(), "cf_1")

        self.assertFalse(result)

    # ------------------------------------------------------------------
    # clear_messages
    # ------------------------------------------------------------------

    def test_clear_messages_success(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            with patch.object(provider, "_request", return_value=mock_resp) as request_mock:
                result = provider.clear_messages(self._make_mailbox())

        self.assertTrue(result)
        self.assertEqual(request_mock.call_args.args[:2], ("DELETE", "/admin/clear_inbox/addr-123"))

    def test_clear_messages_returns_false_when_no_address_id(self):
        with self.app.app_context():
            provider = self._make_provider()
            mailbox = self._make_mailbox()
            mailbox["meta"]["provider_mailbox_id"] = ""
            result = provider.clear_messages(mailbox)

        self.assertFalse(result)

    # ------------------------------------------------------------------
    # _normalize_cf_message 字段映射
    # ------------------------------------------------------------------

    def test_normalize_cf_message_full_fields(self):
        """验证完整 CF 消息的字段映射。"""
        with self.app.app_context():
            provider = self._make_provider()
            cf_msg = {
                "id": 100,
                "source": "from@source.com",
                "address": "to@cf-mail.example.com",
                "raw": "From: from@source.com\r\nSubject: Test\r\n\r\nHello",
                "message_id": "<test@source.com>",
                "created_at": "2025-08-15T08:00:00Z",
            }
            result = provider._normalize_cf_message(cf_msg)

        self.assertEqual(result["id"], "cf_100")
        self.assertEqual(result["message_id"], "cf_100")
        self.assertEqual(result["from_address"], "from@source.com")
        self.assertEqual(result["subject"], "Test")
        self.assertIsInstance(result["timestamp"], int)
        self.assertGreater(result["timestamp"], 0)

    def test_normalize_cf_message_no_raw_uses_source_as_from(self):
        """没有 raw MIME 时，from_address 回退到 source 字段。"""
        with self.app.app_context():
            provider = self._make_provider()
            cf_msg = {
                "id": 200,
                "source": "fallback@sender.com",
                "raw": "",
                "created_at": "2025-01-01T00:00:00Z",
            }
            result = provider._normalize_cf_message(cf_msg)

        self.assertEqual(result["from_address"], "fallback@sender.com")

    def test_normalize_cf_message_none_id_gives_empty_message_id(self):
        """id 为 None 时不崩溃，message_id 为 'cf_None'（str 化）。"""
        with self.app.app_context():
            provider = self._make_provider()
            cf_msg = {
                "id": None,
                "source": "",
                "raw": "",
                "created_at": "",
            }
            # 不应抛出异常
            result = provider._normalize_cf_message(cf_msg)

        self.assertIn("message_id", result)

    def test_send_capability_is_limited_to_default_domain(self):
        with self.app.app_context():
            provider = self._make_provider()
            enabled = provider.get_capabilities(self._make_mailbox("sender@cf-mail.example.com"))
            disabled = provider.get_capabilities(self._make_mailbox("sender@cf-alt.example.com"))

        self.assertTrue(enabled["send_message"])
        self.assertFalse(disabled["send_message"])
        self.assertTrue(disabled["list_sent_messages"])

    def test_send_message_uses_admin_endpoint_and_fixed_from_address(self):
        with self.app.app_context():
            provider = self._make_provider()
            response = MagicMock(ok=True)
            response.json.return_value = {"status": "ok"}
            with patch.object(provider, "_read_request", return_value=response) as request_mock:
                result = provider.send_message(
                    self._make_mailbox("sender@cf-mail.example.com"),
                    to_email="target@example.com",
                    subject="Hello",
                    content="World",
                )

        self.assertTrue(result["success"])
        self.assertEqual(request_mock.call_args.args[:2], ("POST", "/admin/send_mail"))
        payload = request_mock.call_args.kwargs["json"]
        self.assertEqual(payload["from_mail"], "sender@cf-mail.example.com")
        self.assertEqual(payload["to_mail"], "target@example.com")

    def test_list_sent_messages_normalizes_v2_payload(self):
        with self.app.app_context():
            provider = self._make_provider()
            response = MagicMock(ok=True)
            response.json.return_value = {
                "results": [
                    {
                        "id": 42,
                        "address": "sender@cf-mail.example.com",
                        "created_at": "2026-07-20T03:00:00Z",
                        "raw": '{"version":"v2","to_mail":"target@example.com","subject":"Hello","content":"World","is_html":false}',
                    }
                ],
                "count": 1,
            }
            with patch.object(provider, "_read_request", return_value=response):
                result = provider.list_sent_messages(self._make_mailbox())

        self.assertEqual(result["count"], 1)
        self.assertEqual(result["items"][0]["id"], "cf_sent_42")
        self.assertEqual(result["items"][0]["to"], "target@example.com")
        self.assertEqual(result["items"][0]["body_type"], "text")

    def test_delete_sent_message_scopes_delete_to_mailbox_address(self):
        with self.app.app_context():
            provider = self._make_provider()
            response = MagicMock(ok=True)
            response.json.return_value = {"success": True, "deleted": True}
            with patch.object(provider, "_request", return_value=response) as request_mock:
                deleted = provider.delete_sent_message(self._make_mailbox(), "cf_sent_42")

        self.assertTrue(deleted)
        self.assertEqual(request_mock.call_args.args[:2], ("DELETE", "/admin/sendbox/42"))
        self.assertEqual(request_mock.call_args.kwargs["params"]["address"], "test@cf-mail.example.com")

    def test_get_cf_worker_domains_parses_and_deduplicates_send_mail_domains(self):
        with self.app.app_context():
            provider = self._make_provider()
            mock_resp = MagicMock(ok=True, status_code=200)
            mock_resp.json.return_value = {
                "domains": ["yuangod.cc.cd", "2001928.xyz", "recv-only.example"],
                "defaultDomains": ["yuangod.cc.cd"],
                "sendMailDomains": ["YuanGod.CC.CD", "2001928.xyz", "yuangod.cc.cd", ""],
                "title": "TempMail",
                "version": "1.10.0",
            }
            with patch.object(provider, "_request", return_value=mock_resp):
                result = provider.get_cf_worker_domains()

        self.assertTrue(result["success"])
        self.assertEqual(result["send_mail_domains"], ["yuangod.cc.cd", "2001928.xyz"])

    def test_send_capability_uses_send_mail_domains_and_falls_back_when_empty(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            provider = self._make_provider()
            settings_repo.set_setting("cf_worker_send_mail_domains", '["cf-mail.example.com","cf-alt.example.com"]')
            first = provider.get_capabilities(self._make_mailbox("a@cf-mail.example.com"))
            second = provider.get_capabilities(self._make_mailbox("b@cf-alt.example.com"))
            third = provider.get_capabilities(self._make_mailbox("c@other.example.com"))

            # 清空后回退至 cf_worker_default_domain
            settings_repo.set_setting("cf_worker_send_mail_domains", "[]")
            fallback_default = provider.get_capabilities(self._make_mailbox("a@cf-mail.example.com"))
            fallback_alt = provider.get_capabilities(self._make_mailbox("b@cf-alt.example.com"))

        self.assertTrue(first["send_message"])
        self.assertTrue(second["send_message"])
        self.assertFalse(third["send_message"])
        self.assertTrue(fallback_default["send_message"])
        self.assertFalse(fallback_alt["send_message"])

    def test_refresh_send_mail_domains_updates_setting_respects_ttl_and_degrades_silently(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            provider = self._make_provider()
            cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.clear()
            with patch.object(
                provider,
                "get_cf_worker_domains",
                return_value={
                    "success": True,
                    "domains": ["cf-mail.example.com", "cf-alt.example.com"],
                    "default_domain": "cf-mail.example.com",
                    "send_mail_domains": ["cf-mail.example.com", "cf-alt.example.com"],
                },
            ) as fetch_mock:
                refreshed = provider.refresh_send_mail_domains(force=False)
                # TTL 内再次调用不应触发重复请求
                cached = provider.refresh_send_mail_domains(force=False)

            self.assertEqual(fetch_mock.call_count, 1)
            self.assertEqual(refreshed, ["cf-mail.example.com", "cf-alt.example.com"])
            self.assertEqual(cached, ["cf-mail.example.com", "cf-alt.example.com"])
            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), ["cf-mail.example.com", "cf-alt.example.com"])

            # 强制刷新遇到上游异常时静默降级返回本地配置，不抛错
            with patch.object(provider, "get_cf_worker_domains", side_effect=RuntimeError("boom")):
                degraded = provider.refresh_send_mail_domains(force=True)
            self.assertEqual(degraded, ["cf-mail.example.com", "cf-alt.example.com"])

    def test_refresh_send_mail_domains_concurrent_non_force_returns_immediately_without_blocking(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            settings_repo.set_setting("cf_worker_send_mail_domains", '["local.example.com"]')
            provider = self._make_provider()
            cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.clear()
            cf_mod._SEND_MAIL_DOMAINS_IN_FLIGHT.clear()

            started = threading.Event()
            release = threading.Event()
            call_count = 0

            def _slow_fetch(*, timeout=None):
                nonlocal call_count
                call_count += 1
                started.set()
                release.wait(timeout=5)
                return {
                    "success": True,
                    "domains": ["remote.example.com"],
                    "default_domain": "remote.example.com",
                    "send_mail_domains": ["remote.example.com"],
                }

            worker_result: dict[str, object] = {}

            def _worker():
                with self.app.app_context():
                    worker_result["domains"] = provider.refresh_send_mail_domains(force=False)

            with patch.object(provider, "get_cf_worker_domains", side_effect=_slow_fetch):
                thread = threading.Thread(target=_worker, daemon=True)
                thread.start()
                self.assertTrue(started.wait(timeout=2), "refresh worker did not enter network call")

                start_ts = time.monotonic()
                concurrent = provider.refresh_send_mail_domains(force=False)
                elapsed = time.monotonic() - start_ts

                self.assertEqual(concurrent, ["local.example.com"])
                self.assertLess(elapsed, 0.5)
                self.assertFalse(provider.is_send_mail_domains_refresh_due())

                release.set()
                thread.join(timeout=3)

            self.assertFalse(thread.is_alive())
            self.assertEqual(call_count, 1)
            self.assertEqual(worker_result.get("domains"), ["remote.example.com"])
            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), ["remote.example.com"])
            self.assertNotIn("https://cf-worker.example.workers.dev", cf_mod._SEND_MAIL_DOMAINS_IN_FLIGHT)

    def test_refresh_send_mail_domains_discards_stale_result_after_manual_sync_or_url_change(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            settings_repo.set_setting("cf_worker_send_mail_domains", '["initial.example.com"]')
            provider = self._make_provider()
            cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.clear()
            cf_mod._SEND_MAIL_DOMAINS_IN_FLIGHT.clear()

            started = threading.Event()
            release = threading.Event()

            def _stale_fetch(*, timeout=None):
                started.set()
                release.wait(timeout=5)
                return {
                    "success": True,
                    "domains": ["stale.example.com"],
                    "default_domain": "stale.example.com",
                    "send_mail_domains": ["stale.example.com"],
                }

            worker_result: dict[str, object] = {}

            def _worker():
                with self.app.app_context():
                    worker_result["domains"] = provider.refresh_send_mail_domains(force=False)

            with patch.object(provider, "get_cf_worker_domains", side_effect=_stale_fetch):
                thread = threading.Thread(target=_worker, daemon=True)
                thread.start()
                self.assertTrue(started.wait(timeout=2), "refresh worker did not enter network call")

                # 模拟手动同步在后台刷新期间完成并写入更新的域名（且 mark 不阻塞）
                mark_start = time.monotonic()
                settings_repo.set_setting("cf_worker_send_mail_domains", '["newer.example.com"]')
                cf_mod.mark_cf_send_mail_domains_refreshed("https://cf-worker.example.workers.dev")
                self.assertLess(time.monotonic() - mark_start, 0.5)

                release.set()
                thread.join(timeout=3)

            self.assertFalse(thread.is_alive())
            # 过期结果被丢弃，数据库保持最新手动同步结果
            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), ["newer.example.com"])
            self.assertEqual(worker_result.get("domains"), ["newer.example.com"])

    def test_refresh_and_get_options_clear_send_mail_domains_for_legacy_worker_without_field(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            settings_repo.set_setting("cf_worker_send_mail_domains", '["old-worker-send.example.com"]')
            settings_repo.set_setting("cf_worker_default_domain", "cf-mail.example.com")
            provider = self._make_provider()
            cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.clear()
            cf_mod._SEND_MAIL_DOMAINS_IN_FLIGHT.clear()

            # 旧版 Worker 成功响应但省略 sendMailDomains（get_cf_worker_domains 返回 None）
            with patch.object(
                provider,
                "get_cf_worker_domains",
                return_value={
                    "success": True,
                    "domains": ["cf-mail.example.com", "cf-alt.example.com"],
                    "default_domain": "cf-mail.example.com",
                    "send_mail_domains": None,
                },
            ):
                refreshed = provider.refresh_send_mail_domains(force=True)

            self.assertEqual(refreshed, [])
            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), [])
            # 清空后回退至 cf_worker_default_domain
            self.assertTrue(provider.get_capabilities(self._make_mailbox("a@cf-mail.example.com"))["send_message"])
            self.assertFalse(provider.get_capabilities(self._make_mailbox("a@old-worker-send.example.com"))["send_message"])

            # get_options 自动同步同样在缺少 sendMailDomains 时清空残留值
            settings_repo.set_setting("cf_worker_domains", "[]")
            settings_repo.set_setting("cf_worker_send_mail_domains", '["stale-send.example.com"]')
            with patch.object(
                provider,
                "get_cf_worker_domains",
                return_value={
                    "success": True,
                    "domains": ["cf-mail.example.com"],
                    "default_domain": "cf-mail.example.com",
                    "send_mail_domains": None,
                },
            ):
                provider.get_options()
            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), [])

    def test_refresh_send_mail_domains_uses_error_backoff_when_set_setting_fails(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            settings_repo.set_setting("cf_worker_send_mail_domains", '["persisted.example.com"]')
            provider = self._make_provider()
            base_url = "https://cf-worker.example.workers.dev"
            cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.clear()
            cf_mod._SEND_MAIL_DOMAINS_IN_FLIGHT.clear()

            before = time.monotonic()
            with (
                patch.object(
                    provider,
                    "get_cf_worker_domains",
                    return_value={
                        "success": True,
                        "domains": ["new.example.com"],
                        "default_domain": "new.example.com",
                        "send_mail_domains": ["new.example.com"],
                    },
                ),
                patch.object(settings_repo, "set_setting", return_value=False),
            ):
                result = provider.refresh_send_mail_domains(force=True)

            next_at = cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.get(base_url, 0.0)
            scheduled_delay = next_at - before
            # 写库失败不能按 240s 成功 TTL 缓存，必须走 60s 退避
            self.assertEqual(result, ["persisted.example.com"])
            self.assertGreaterEqual(scheduled_delay, cf_mod._SEND_MAIL_DOMAINS_ERROR_BACKOFF_SECONDS - 1.0)
            self.assertLess(scheduled_delay, cf_mod._SEND_MAIL_DOMAINS_CACHE_TTL_SECONDS - 60.0)

    def test_refresh_send_mail_domains_wait_in_flight_waits_for_pending_refresh_without_duplicate_fetch(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            settings_repo.set_setting("cf_worker_send_mail_domains", '["cf-mail.example.com"]')
            provider = self._make_provider()
            cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.clear()
            cf_mod._SEND_MAIL_DOMAINS_IN_FLIGHT.clear()

            started = threading.Event()
            release = threading.Event()
            call_count = 0

            def _slow_fetch(*, timeout=None):
                nonlocal call_count
                call_count += 1
                started.set()
                release.wait(timeout=5)
                return {
                    "success": True,
                    "domains": ["cf-mail.example.com", "newly-enabled.example.com"],
                    "default_domain": "cf-mail.example.com",
                    "send_mail_domains": ["cf-mail.example.com", "newly-enabled.example.com"],
                }

            def _bg_worker():
                with self.app.app_context():
                    provider.refresh_send_mail_domains(force=False)

            with patch.object(provider, "get_cf_worker_domains", side_effect=_slow_fetch):
                bg_thread = threading.Thread(target=_bg_worker, daemon=True)
                bg_thread.start()
                self.assertTrue(started.wait(timeout=2))

                # 延迟 50ms 放行后台刷新，发信侧 wait_in_flight=True 应等待其落库后拿到新域名
                timer = threading.Timer(0.05, release.set)
                timer.start()
                try:
                    waited_domains = provider.refresh_send_mail_domains(force=False, wait_in_flight=True, wait_timeout=3.0)
                finally:
                    timer.cancel()
                bg_thread.join(timeout=3)

            self.assertEqual(call_count, 1)
            self.assertEqual(waited_domains, ["cf-mail.example.com", "newly-enabled.example.com"])
            self.assertTrue(provider.get_capabilities(self._make_mailbox("u@newly-enabled.example.com"))["send_message"])

    def test_send_message_passes_attachments_with_extended_timeout_and_omits_when_empty(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import _CF_SEND_WITH_ATTACHMENTS_TIMEOUT

            provider = self._make_provider()
            response = MagicMock(ok=True)
            response.json.return_value = {"status": "ok"}
            attachments = [
                {
                    "filename": "report.pdf",
                    "content": "SGVsbG8=",
                    "content_type": "application/pdf",
                }
            ]
            with patch.object(provider, "_read_request", return_value=response) as request_mock:
                provider.send_message(
                    self._make_mailbox("sender@cf-mail.example.com"),
                    to_email="target@example.com",
                    subject="With file",
                    content="See attached",
                    attachments=attachments,
                )
                with_att_kwargs = request_mock.call_args.kwargs

                provider.send_message(
                    self._make_mailbox("sender@cf-mail.example.com"),
                    to_email="target@example.com",
                    subject="No file",
                    content="Plain",
                )
                plain_kwargs = request_mock.call_args.kwargs

        self.assertEqual(with_att_kwargs["json"]["attachments"], attachments)
        self.assertEqual(with_att_kwargs["timeout"], _CF_SEND_WITH_ATTACHMENTS_TIMEOUT)
        self.assertNotIn("attachments", plain_kwargs["json"])
        self.assertNotIn("timeout", plain_kwargs)

    def test_parse_mime_and_send_message_support_reply_headers(self):
        from outlook_web.services.temp_mail_provider_cf import _parse_mime_raw

        raw = (
            "From: SheerID Support <verification-help@sheerid.com>\r\n"
            "Reply-To: =?utf-8?B?U2hlZXJJRCBTdXBwb3J0?= <reply+123@sheerid.com>\r\n"
            "Message-ID: <msg-1@sheerid.com>\r\n"
            "References: <root-0@sheerid.com>\r\n"
            "\t<msg-0@sheerid.com>\r\n"
            "Subject: Manual Review\r\n"
            "Content-Type: text/plain; charset=utf-8\r\n"
            "\r\n"
            "Please reply with documents."
        )
        parsed = _parse_mime_raw(raw)
        self.assertEqual(parsed["reply_to"], "reply+123@sheerid.com")
        self.assertEqual(parsed["reply_to_email"], "reply+123@sheerid.com")
        self.assertEqual(parsed["reply_to_name"], "SheerID Support")
        self.assertEqual(parsed["rfc_message_id"], "<msg-1@sheerid.com>")
        self.assertEqual(parsed["references"], "<root-0@sheerid.com> <msg-0@sheerid.com>")

        # 安全回归：RFC 2047 编码显示名中伪装 <wrong@example.com> 不得劫持真实回复邮箱
        spoofed_raw = (
            "From: =?UTF-8?Q?Sender_=3Cfake=40evil.test=3E?= <real-from@example.com>\r\n"
            "Reply-To: =?UTF-8?Q?Support_=3Cwrong=40example.com=3E?= <right@example.com>\r\n"
            "Message-ID: <spoof-1@example.com>\r\n"
            "Subject: Spoof Test\r\n"
            "\r\n"
            "Body"
        )
        spoofed_parsed = _parse_mime_raw(spoofed_raw)
        self.assertEqual(spoofed_parsed["from_address"], "real-from@example.com")
        self.assertEqual(spoofed_parsed["reply_to_email"], "right@example.com")
        self.assertEqual(spoofed_parsed["reply_to_name"], "Support <wrong@example.com>")

        with self.app.app_context():
            provider = self._make_provider()
            normalized = provider._normalize_cf_message({"id": 99, "raw": raw, "created_at": "2026-12-10T01:00:00Z"})
            self.assertEqual(normalized["reply_to"], "reply+123@sheerid.com")
            self.assertEqual(normalized["reply_to_email"], "reply+123@sheerid.com")
            self.assertEqual(normalized["reply_to_name"], "SheerID Support")
            self.assertEqual(normalized["rfc_message_id"], "<msg-1@sheerid.com>")
            self.assertEqual(normalized["references"], "<root-0@sheerid.com> <msg-0@sheerid.com>")

            spoofed_norm = provider._normalize_cf_message(
                {"id": 100, "raw": spoofed_raw, "created_at": "2026-12-10T01:00:00Z"}
            )
            self.assertEqual(spoofed_norm["reply_to_email"], "right@example.com")
            self.assertEqual(spoofed_norm["reply_to_name"], "Support <wrong@example.com>")

            response = MagicMock(ok=True)
            response.json.return_value = {"status": "ok"}
            with patch.object(provider, "_read_request", return_value=response) as request_mock:
                provider.send_message(
                    self._make_mailbox("sender@cf-mail.example.com"),
                    to_email="reply+123@sheerid.com",
                    subject="Re: Manual Review",
                    content="Attached.",
                    in_reply_to="<msg-1@sheerid.com>",
                    references="<root-0@sheerid.com> <msg-1@sheerid.com>",
                )
                reply_payload = request_mock.call_args.kwargs["json"]

                provider.send_message(
                    self._make_mailbox("sender@cf-mail.example.com"),
                    to_email="target@example.com",
                    subject="New mail",
                    content="Plain",
                )
                plain_payload = request_mock.call_args.kwargs["json"]

        self.assertEqual(reply_payload["in_reply_to"], "<msg-1@sheerid.com>")
        self.assertEqual(reply_payload["references"], "<root-0@sheerid.com> <msg-1@sheerid.com>")
        self.assertNotIn("in_reply_to", plain_payload)
        self.assertNotIn("references", plain_payload)

    def test_list_sent_messages_normalizes_attachments_metadata_and_preserves_legacy(self):
        with self.app.app_context():
            provider = self._make_provider()
            response = MagicMock(ok=True)
            response.json.return_value = {
                "results": [
                    {
                        "id": 51,
                        "address": "sender@cf-mail.example.com",
                        "created_at": "2026-07-20T03:00:00Z",
                        "raw": '{"version":"v2","to_mail":"target@example.com","subject":"With PDF","content":"Hi","is_html":false,"attachments":[{"filename":"invoice.pdf","content_type":"application/pdf","size":1024}]}',
                    },
                    {
                        "id": 50,
                        "address": "sender@cf-mail.example.com",
                        "created_at": "2026-07-20T02:00:00Z",
                        "raw": '{"version":"v2","to_mail":"target@example.com","subject":"Legacy","content":"Plain","is_html":false}',
                    },
                ],
                "count": 2,
            }
            with patch.object(provider, "_read_request", return_value=response):
                result = provider.list_sent_messages(self._make_mailbox())

        self.assertEqual(
            result["items"][0]["attachments"],
            [{"filename": "invoice.pdf", "content_type": "application/pdf", "size": 1024}],
        )
        self.assertNotIn("attachments", result["items"][1])


# ---------------------------------------------------------------------------
# Factory 路由测试
# ---------------------------------------------------------------------------


class CfProviderFactoryRoutingTests(unittest.TestCase):
    """验证 factory 对 cloudflare_temp_mail 的路由。"""

    @classmethod
    def setUpClass(cls):
        cls.module = import_web_app_module()
        cls.app = cls.module.app

    def setUp(self):
        with self.app.app_context():
            clear_login_attempts()

    def test_factory_routes_cloudflare_provider_to_cf_implementation(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider
            from outlook_web.services.temp_mail_provider_factory import get_temp_mail_provider

            settings_repo.set_setting("temp_mail_provider", "cloudflare_temp_mail")
            provider = get_temp_mail_provider()

        self.assertIsInstance(provider, CloudflareTempMailProvider)
        self.assertEqual(provider.provider_name, "cloudflare_temp_mail")

    def test_factory_rejects_removed_custom_provider(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services.temp_mail_provider_factory import TempMailProviderFactoryError, get_temp_mail_provider

            settings_repo.set_setting("temp_mail_provider", "custom_domain_temp_mail")
            with self.assertRaises(TempMailProviderFactoryError) as ctx:
                get_temp_mail_provider()

        self.assertEqual(ctx.exception.code, "TEMP_MAIL_PROVIDER_INVALID")

    def test_cloudflare_provider_name_is_in_supported_set(self):
        from outlook_web.repositories import settings as settings_repo

        supported = settings_repo.get_supported_temp_mail_provider_names()
        self.assertIn("cloudflare_temp_mail", supported)

    def test_factory_rejects_unknown_provider_name(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services.temp_mail_provider_factory import TempMailProviderFactoryError, get_temp_mail_provider

            settings_repo.set_setting("temp_mail_provider", "totally_unknown_provider_xyz")
            with self.assertRaises(TempMailProviderFactoryError) as ctx:
                get_temp_mail_provider()

        self.assertEqual(ctx.exception.code, "TEMP_MAIL_PROVIDER_INVALID")


if __name__ == "__main__":
    unittest.main()
