from __future__ import annotations

import re
import shutil
import subprocess
import unittest
from pathlib import Path
from unittest.mock import patch

from tests._import_app import clear_login_attempts, import_web_app_module


class TempMailTargetContractTests(unittest.TestCase):
    """
    这组测试用于固定 TDD 中的目标契约。
    已落地的契约应直接转成正式通过，剩余未完成项再继续补。
    """

    @classmethod
    def setUpClass(cls):
        cls.module = import_web_app_module()
        cls.app = cls.module.app

    def setUp(self):
        with self.app.app_context():
            clear_login_attempts()
            from outlook_web.db import get_db
            from outlook_web.repositories import settings as settings_repo

            db = get_db()
            db.execute("DELETE FROM external_probe_cache")
            db.execute("DELETE FROM external_api_keys")
            db.execute("DELETE FROM temp_email_messages WHERE email_address LIKE '%@test.example'")
            db.execute("DELETE FROM temp_emails WHERE email LIKE '%@test.example'")
            db.commit()
            settings_repo.set_setting("external_api_key", "contract-key")
            settings_repo.set_setting("temp_mail_provider", "cloudflare_temp_mail")
            settings_repo.set_setting("cf_worker_base_url", "")
            settings_repo.set_setting("cf_worker_admin_key", "")
            settings_repo.set_setting("cf_worker_domains", "[]")
            settings_repo.set_setting("cf_worker_default_domain", "")
            settings_repo.set_setting("cf_worker_prefix_rules", "{}")

    def _login(self, client):
        resp = client.post("/login", json={"password": "testpass123"})
        self.assertEqual(resp.status_code, 200)
        self.assertTrue(resp.get_json().get("success"))

    def _get_text(self, client, path: str) -> str:
        resp = client.get(path)
        try:
            self.assertEqual(resp.status_code, 200)
            return resp.data.decode("utf-8")
        finally:
            resp.close()

    def _create_temp_mail_message(
        self,
        email_addr: str,
        content: str,
        *,
        message_id: str = "msg-1",
        subject: str = "Verify your account",
    ) -> None:
        with self.app.app_context():
            from outlook_web.repositories import temp_emails as temp_emails_repo

            temp_emails_repo.create_temp_email(
                email_addr=email_addr,
                mailbox_type="user",
                visible_in_ui=True,
                source="custom_domain_temp_mail",
                meta={
                    "provider_name": "cloudflare_temp_mail",
                    "provider_jwt": "jwt-target-contract",
                    "provider_mailbox_id": "1",
                },
            )
            temp_emails_repo.save_temp_email_messages(
                email_addr,
                [
                    {
                        "id": message_id,
                        "from_address": "noreply@example.com",
                        "subject": subject,
                        "content": content,
                        "html_content": "",
                        "timestamp": 1711111111,
                    }
                ],
            )

    def _provider_message(
        self,
        content: str,
        *,
        message_id: str = "msg-1",
        subject: str = "Verify your account",
    ) -> dict[str, object]:
        return {
            "id": message_id,
            "from_address": "noreply@example.com",
            "subject": subject,
            "content": content,
            "html_content": "",
            "timestamp": 1711111111,
        }

    def test_temp_email_options_endpoint_returns_domain_and_prefix_rules(self):
        client = self.app.test_client()
        self._login(client)

        resp = client.get("/api/temp-emails/options")

        self.assertEqual(resp.status_code, 200)
        data = resp.get_json()
        self.assertTrue(data["success"])
        self.assertIn("options", data)
        self.assertEqual(data["options"]["domain_strategy"], "auto_or_manual")
        self.assertIn("domains", data["options"])
        self.assertIn("prefix_rules", data["options"])

    def test_temp_email_extract_verification_endpoint_returns_code_and_link(self):
        content = "Code: 123456 https://verify.example/link"
        self._create_temp_mail_message("demo123@test.example", content)
        sample_msg = self._provider_message(content)

        client = self.app.test_client()
        self._login(client)
        with (
            patch(
                "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.list_messages",
                return_value=[sample_msg],
            ),
            patch(
                "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.get_message_detail",
                return_value=sample_msg,
            ),
        ):
            resp = client.get("/api/temp-emails/demo123@test.example/extract-verification")

        self.assertEqual(resp.status_code, 200)
        data = resp.get_json()
        self.assertTrue(data["success"])
        self.assertIn("data", data)
        self.assertIn("verification_code", data["data"])
        self.assertIn("verification_link", data["data"])
        self.assertIn("formatted", data["data"])

    def test_temp_email_verification_field_code_returns_code_only(self):
        content = "Code: 123456 https://verify.example/link"
        self._create_temp_mail_message("codeonly@test.example", content)
        sample_msg = self._provider_message(content)

        client = self.app.test_client()
        self._login(client)
        with (
            patch(
                "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.list_messages",
                return_value=[sample_msg],
            ),
            patch(
                "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.get_message_detail",
                return_value=sample_msg,
            ),
        ):
            resp = client.get(
                "/api/temp-emails/codeonly@test.example/verification?field=code&code_length=6-6&code_source=content"
            )

        self.assertEqual(resp.status_code, 200)
        payload = resp.get_json() or {}
        data = payload.get("data") or {}
        self.assertTrue(payload.get("success"))
        self.assertEqual(data.get("verification_code"), "123456")
        self.assertIsNone(data.get("verification_link"))
        self.assertEqual(data.get("formatted"), "123456")

    def test_temp_email_verification_field_code_404s_for_link_only_message(self):
        content = "Use this verification link: https://verify.example/link"
        self._create_temp_mail_message("linkonly@test.example", content)
        sample_msg = self._provider_message(content)

        client = self.app.test_client()
        self._login(client)
        with (
            patch(
                "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.list_messages",
                return_value=[sample_msg],
            ),
            patch(
                "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.get_message_detail",
                return_value=sample_msg,
            ),
        ):
            resp = client.get("/api/temp-emails/linkonly@test.example/verification?field=code&code_source=content")

        self.assertEqual(resp.status_code, 404)
        payload = resp.get_json() or {}
        self.assertFalse(payload.get("success"))

    def test_external_apply_endpoint_returns_hidden_task_mailbox(self):
        client = self.app.test_client()

        with patch(
            "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.create_mailbox",
            return_value={
                "success": True,
                "email": "demo123@test.example",
                "provider_name": "cloudflare_temp_mail",
                "meta": {
                    "provider_name": "cloudflare_temp_mail",
                    "provider_jwt": "jwt-task-apply",
                    "provider_mailbox_id": "2",
                },
            },
        ):
            resp = client.post(
                "/api/external/temp-emails/apply",
                headers={"X-API-Key": "contract-key"},
                json={
                    "caller_id": "register-worker-1",
                    "task_id": "job-001",
                    "prefix": "demo123",
                    "domain": "test.example",
                },
            )

        self.assertEqual(resp.status_code, 200)
        data = resp.get_json()
        self.assertTrue(data["success"])
        self.assertEqual(data["code"], "OK")
        self.assertIn("data", data)
        self.assertIn("email", data["data"])
        self.assertIn("task_token", data["data"])
        self.assertEqual(data["data"]["visible_in_ui"], False)

    def test_external_finish_endpoint_marks_task_mailbox_finished(self):
        with self.app.app_context():
            from outlook_web.repositories import temp_emails as temp_emails_repo

            temp_emails_repo.create_temp_email(
                email_addr="finish@test.example",
                mailbox_type="task",
                visible_in_ui=False,
                source="custom_domain_temp_mail",
                task_token="tmptask_demo",
                consumer_key="legacy:settings.external_api_key",
                caller_id="worker",
                task_id="job-001",
            )

        client = self.app.test_client()

        resp = client.post(
            "/api/external/temp-emails/tmptask_demo/finish",
            headers={"X-API-Key": "contract-key"},
            json={"result": "success", "detail": "done"},
        )

        self.assertEqual(resp.status_code, 200)
        data = resp.get_json()
        self.assertTrue(data["success"])
        self.assertEqual(data["data"]["task_token"], "tmptask_demo")
        self.assertEqual(data["data"]["status"], "finished")

    def test_temp_email_send_and_sent_items_endpoints_use_service_contract(self):
        client = self.app.test_client()
        self._login(client)

        with patch(
            "outlook_web.controllers.temp_emails.temp_mail_service.send_message",
            return_value={"success": True, "status": "ok"},
        ) as send_mock:
            send_resp = client.post(
                "/api/temp-emails/sender@test.example/send",
                json={
                    "to_email": "target@example.com",
                    "subject": "Hello",
                    "content": "World",
                    "is_html": False,
                },
            )

        self.assertEqual(send_resp.status_code, 200)
        self.assertTrue(send_resp.get_json()["success"])
        self.assertEqual(send_mock.call_args.kwargs["to_email"], "target@example.com")

        with patch(
            "outlook_web.controllers.temp_emails.temp_mail_service.list_sent_messages",
            return_value={"items": [{"id": "cf_sent_1", "subject": "Hello"}], "count": 1},
        ):
            sent_resp = client.get("/api/temp-emails/sender@test.example/sent?limit=20&offset=0")

        self.assertEqual(sent_resp.status_code, 200)
        sent_data = sent_resp.get_json()
        self.assertEqual(sent_data["count"], 1)
        self.assertEqual(sent_data["sent_items"][0]["id"], "cf_sent_1")

    def test_external_temp_email_send_requires_api_key_and_respects_mailbox_scope(self):
        email_addr = "external-sender@test.example"
        with self.app.app_context():
            from outlook_web.repositories import temp_emails as temp_emails_repo

            temp_emails_repo.create_temp_email(
                email_addr=email_addr,
                mailbox_type="user",
                visible_in_ui=True,
                source="custom_domain_temp_mail",
                meta={"provider_name": "custom_domain_temp_mail"},
            )

        client = self.app.test_client()
        payload = {"to_email": "target@example.com", "subject": "Hello", "content": "World"}
        missing_key_resp = client.post(f"/api/external/temp-emails/{email_addr}/send", json=payload)
        self.assertEqual(missing_key_resp.status_code, 401)

        with patch(
            "outlook_web.controllers.external_temp_emails.temp_mail_service.send_message",
            return_value={"success": True, "status": "ok"},
        ) as send_mock:
            send_resp = client.post(
                f"/api/external/temp-emails/{email_addr}/send",
                headers={"X-API-Key": "contract-key"},
                json=payload,
            )

        self.assertEqual(send_resp.status_code, 200)
        self.assertTrue(send_resp.get_json()["success"])
        self.assertEqual(send_mock.call_args.args[0]["kind"], "temp")
        self.assertEqual(send_mock.call_args.kwargs["to_email"], "target@example.com")

    def test_temp_email_send_validates_attachments_and_forwards_valid_payload(self):
        import base64

        from outlook_web.services.temp_mail_service import TempMailError, TempMailService, _validate_send_attachments

        valid_b64 = base64.b64encode(b"hello attachment").decode("ascii")
        validated = _validate_send_attachments(
            [{"filename": "demo.pdf", "content": valid_b64, "content_type": "application/pdf"}]
        )
        self.assertEqual(
            validated,
            [{"filename": "demo.pdf", "content": valid_b64, "content_type": "application/pdf"}],
        )

        # 超过 5 个附件
        with self.assertRaises(TempMailError):
            _validate_send_attachments([{"filename": f"f{i}.txt", "content": valid_b64} for i in range(6)])

        # 路径穿越、空名、控制字符、危险后缀（含 Resend 禁止的 .ade/.exe 及 .sh）
        for bad_name in ("", "../secret.txt", "a/b.txt", "a\\b.txt", "bad\x00.txt", "virus.exe", "db.ade", "run.sh"):
            with self.assertRaises(TempMailError, msg=f"should reject {bad_name!r}"):
                _validate_send_attachments([{"filename": bad_name, "content": valid_b64}])

        # 非法 Base64、data: 前缀、非规范填充位、空内容
        for bad_content in ("", "not-base64!", f"data:text/plain;base64,{valid_b64}", "Zh==", "AAA\n"):
            with self.assertRaises(TempMailError, msg=f"should reject {bad_content!r}"):
                _validate_send_attachments([{"filename": "note.txt", "content": bad_content}])

        # 单文件超 10 MB
        oversized_single = base64.b64encode(b"a" * (10 * 1024 * 1024 + 1)).decode("ascii")
        with self.assertRaises(TempMailError):
            _validate_send_attachments([{"filename": "big.bin", "content": oversized_single}])

        # 总大小超 15 MB（两个 8 MB 文件）
        eight_mb = base64.b64encode(b"b" * (8 * 1024 * 1024)).decode("ascii")
        with self.assertRaises(TempMailError):
            _validate_send_attachments(
                [
                    {"filename": "part1.bin", "content": eight_mb},
                    {"filename": "part2.bin", "content": eight_mb},
                ]
            )

        # 控制器透传 attachments（内部与外部接口均兼容）
        client = self.app.test_client()
        self._login(client)
        attachments = [{"filename": "report.txt", "content": valid_b64, "content_type": "text/plain"}]
        with patch(
            "outlook_web.controllers.temp_emails.temp_mail_service.send_message",
            return_value={"success": True, "status": "ok"},
        ) as send_mock:
            resp = client.post(
                "/api/temp-emails/sender@test.example/send",
                json={
                    "to_email": "target@example.com",
                    "subject": "Attached",
                    "content": "See file",
                    "attachments": attachments,
                },
            )
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(send_mock.call_args.kwargs["attachments"], attachments)

        # 旧 Provider 不声明 attachments 参数时：无附件兼容调用，带附件明确拒绝
        class _LegacySendProvider:
            provider_name = "legacy_sender"

            def __init__(self):
                self.calls = []

            def get_capabilities(self, mailbox=None):
                return {"send_message": True}

            def send_message(self, mailbox, *, to_email, subject, content, is_html=False, from_name="", to_name=""):
                self.calls.append((to_email, subject))
                return {"success": True, "status": "ok"}

        legacy_provider = _LegacySendProvider()
        mailbox = {
            "kind": "temp",
            "email": "legacy@test.example",
            "source": "custom_domain_temp_mail",
            "provider_name": "legacy_sender",
            "meta": {"provider_name": "legacy_sender"},
        }
        service = TempMailService(provider_factory=lambda provider_name=None: legacy_provider)
        ok_res = service.send_message(mailbox, to_email="to@example.com", subject="Hi", content="Body")
        self.assertTrue(ok_res["success"])
        with self.assertRaises(TempMailError) as ctx:
            service.send_message(
                mailbox,
                to_email="to@example.com",
                subject="Hi",
                content="Body",
                attachments=attachments,
            )
        self.assertEqual(ctx.exception.code, "TEMP_EMAIL_ATTACHMENTS_UNSUPPORTED")

    def test_sync_cf_worker_domains_persists_send_mail_domains(self):
        client = self.app.test_client()
        self._login(client)
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("cf_worker_base_url", "https://cf.example.test")

        with patch(
            "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.get_cf_worker_domains",
            return_value={
                "success": True,
                "domains": ["yuangod.cc.cd", "2001928.xyz"],
                "default_domain": "yuangod.cc.cd",
                "send_mail_domains": ["yuangod.cc.cd", "2001928.xyz"],
                "title": "TempMail",
                "version": "1.10.0",
            },
        ):
            resp = client.post("/api/settings/cf-worker-sync-domains")

        self.assertEqual(resp.status_code, 200)
        data = resp.get_json()
        self.assertTrue(data["success"])
        self.assertEqual(data["send_mail_domains"], ["yuangod.cc.cd", "2001928.xyz"])
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), ["yuangod.cc.cd", "2001928.xyz"])

        # 旧版 Worker 省略 sendMailDomains 时，手动同步应清空历史残留列表以便回退至默认域名
        with patch(
            "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.get_cf_worker_domains",
            return_value={
                "success": True,
                "domains": ["legacy.example.com"],
                "default_domain": "legacy.example.com",
                "send_mail_domains": None,
                "title": "Legacy",
                "version": "1.5.0",
            },
        ):
            legacy_resp = client.post("/api/settings/cf-worker-sync-domains")
        self.assertEqual(legacy_resp.status_code, 200)
        self.assertNotIn("send_mail_domains", legacy_resp.get_json())
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), [])

    def test_settings_put_changing_cf_worker_base_url_clears_send_mail_domains_and_invalidates_cache(self):
        client = self.app.test_client()
        self._login(client)

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            settings_repo.set_setting("cf_worker_base_url", "https://worker-a.example.test")
            settings_repo.set_setting("cf_worker_send_mail_domains", '["a.example.test"]')
            cf_mod.mark_cf_send_mail_domains_refreshed("https://worker-a.example.test")
            gen_before = cf_mod.get_cf_send_mail_domains_generation()

        resp = client.put("/api/settings", json={"cf_worker_base_url": "https://worker-b.example.test"})
        self.assertEqual(resp.status_code, 200)

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            self.assertEqual(settings_repo.get_cf_worker_base_url(), "https://worker-b.example.test")
            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), [])
            self.assertGreater(cf_mod.get_cf_send_mail_domains_generation(), gen_before)
            self.assertEqual(cf_mod._SEND_MAIL_DOMAINS_NEXT_REFRESH_AT, {})

    def test_sync_cf_worker_domains_returns_409_if_base_url_changed_mid_flight(self):
        client = self.app.test_client()
        self._login(client)

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("cf_worker_base_url", "https://worker-a.example.test")
            settings_repo.set_setting("cf_worker_send_mail_domains", "[]")

        def _fetch_and_mutate_url(self_provider, *, timeout=None):
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("cf_worker_base_url", "https://worker-b.example.test", commit=True)
            return {
                "success": True,
                "domains": ["a.example.test"],
                "default_domain": "a.example.test",
                "send_mail_domains": ["a.example.test"],
                "title": "A",
                "version": "1.10.0",
            }

        with patch(
            "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.get_cf_worker_domains",
            new=_fetch_and_mutate_url,
        ):
            resp = client.post("/api/settings/cf-worker-sync-domains")

        self.assertEqual(resp.status_code, 409)
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), [])

    def test_sync_cf_worker_domains_returns_409_if_generation_changed_mid_flight(self):
        client = self.app.test_client()
        self._login(client)

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("cf_worker_base_url", "https://worker-a.example.test")
            settings_repo.set_setting("cf_worker_send_mail_domains", '["fresh.example.test"]')

        def _fetch_with_concurrent_sync(self_provider, *, timeout=None):
            from outlook_web.services import temp_mail_provider_cf as cf_mod

            # 模拟同 URL 上发生了更新的同步或 X -> Y -> X 切换导致 generation 递增
            cf_mod.mark_cf_send_mail_domains_refreshed("https://worker-a.example.test")
            return {
                "success": True,
                "domains": ["stale.example.test"],
                "default_domain": "stale.example.test",
                "send_mail_domains": ["stale.example.test"],
                "title": "Stale",
                "version": "1.10.0",
            }

        with patch(
            "outlook_web.services.temp_mail_provider_cf.CloudflareTempMailProvider.get_cf_worker_domains",
            new=_fetch_with_concurrent_sync,
        ):
            resp = client.post("/api/settings/cf-worker-sync-domains")

        self.assertEqual(resp.status_code, 409)
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_cf_worker_send_mail_domains(), ["fresh.example.test"])

    def test_settings_get_returns_temp_mail_contract_fields(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("temp_mail_provider", "cloudflare_temp_mail")
            settings_repo.set_setting("cf_worker_base_url", "https://temp.example")
            settings_repo.set_setting("cf_worker_admin_key", "cf-admin-secret")
            settings_repo.set_setting(
                "cf_worker_domains",
                '[{"name":"mail.example.com","enabled":true},{"name":"temp.example.net","enabled":true}]',
            )
            settings_repo.set_setting("cf_worker_default_domain", "mail.example.com")
            settings_repo.set_setting(
                "cf_worker_prefix_rules",
                '{"min_length":2,"max_length":24,"pattern":"^[a-z0-9-]+$"}',
            )

        client = self.app.test_client()
        self._login(client)
        resp = client.get("/api/settings")

        self.assertEqual(resp.status_code, 200)
        settings = resp.get_json()["settings"]
        self.assertEqual(settings["temp_mail_provider"], "cloudflare_temp_mail")
        self.assertEqual(settings["cf_worker_base_url"], "https://temp.example")
        self.assertTrue(settings["cf_worker_admin_key_set"])
        self.assertTrue(settings["cf_worker_admin_key_masked"])
        self.assertNotIn("gptmail_api_key_set", settings)
        self.assertNotIn("gptmail_api_key_masked", settings)
        self.assertNotIn("temp_mail_api_key_set", settings)
        self.assertNotIn("temp_mail_api_key_masked", settings)
        self.assertNotEqual(settings["cf_worker_admin_key_masked"], "cf-admin-secret")
        self.assertEqual(
            settings["cf_worker_domains"],
            [
                {"name": "mail.example.com", "enabled": True},
                {"name": "temp.example.net", "enabled": True},
            ],
        )
        self.assertEqual(settings["cf_worker_default_domain"], "mail.example.com")
        self.assertEqual(
            settings["cf_worker_prefix_rules"],
            {"min_length": 2, "max_length": 24, "pattern": "^[a-z0-9-]+$"},
        )

    def test_settings_put_persists_temp_mail_contract_fields(self):
        client = self.app.test_client()
        self._login(client)

        resp = client.put(
            "/api/settings",
            json={
                "temp_mail_provider": "cloudflare_temp_mail",
                "cf_worker_base_url": "https://worker.example",
                "cf_worker_admin_key": "new-cf-secret",
                "cf_worker_domains": [
                    {"name": "mail.example.com", "enabled": True},
                    {"name": "temp.example.net", "enabled": False},
                ],
                "cf_worker_default_domain": "mail.example.com",
                "cf_worker_prefix_rules": {
                    "min_length": 3,
                    "max_length": 18,
                    "pattern": "^[a-z][a-z0-9._-]*$",
                },
            },
        )

        self.assertEqual(resp.status_code, 200)
        self.assertTrue(resp.get_json()["success"])

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_setting("temp_mail_provider"), "cloudflare_temp_mail")
            self.assertEqual(settings_repo.get_setting("cf_worker_base_url"), "https://worker.example")
            self.assertEqual(settings_repo.get_cf_worker_admin_key(), "new-cf-secret")
            self.assertTrue(settings_repo.get_setting("cf_worker_admin_key").startswith("enc:"))
            self.assertEqual(
                settings_repo.get_cf_worker_domains(),
                [
                    {"name": "mail.example.com", "enabled": True},
                    {"name": "temp.example.net", "enabled": False},
                ],
            )
            self.assertEqual(settings_repo.get_cf_worker_default_domain(), "mail.example.com")
            self.assertEqual(
                settings_repo.get_cf_worker_prefix_rules(),
                {"min_length": 3, "max_length": 18, "pattern": "^[a-z][a-z0-9._-]*$"},
            )

    def test_settings_masked_temp_mail_api_key_placeholder_does_not_overwrite(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("cf_worker_admin_key", "keep-this-secret")

        client = self.app.test_client()
        self._login(client)
        masked = client.get("/api/settings").get_json()["settings"]["cf_worker_admin_key_masked"]

        resp = client.put(
            "/api/settings",
            json={"cf_worker_admin_key": masked, "temp_mail_provider": "cloudflare_temp_mail"},
        )
        self.assertEqual(resp.status_code, 200)

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_setting("cf_worker_admin_key"), "keep-this-secret")

    def test_settings_legacy_gptmail_api_key_put_is_ignored_without_polluting_cf_worker_key(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("cf_worker_admin_key", "formal-cf-secret")

        client = self.app.test_client()
        self._login(client)
        resp = client.put(
            "/api/settings",
            json={
                "temp_mail_provider": "cloudflare_temp_mail",
                "gptmail_api_key": "legacy-updated",
                "temp_mail_api_key": "legacy-temp-key",
            },
        )

        self.assertEqual(resp.status_code, 200)

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_cf_worker_admin_key(), "formal-cf-secret")

    def test_temp_emails_schema_supports_visibility_and_task_ownership_fields(self):
        with self.app.app_context():
            from outlook_web.db import get_db

            db = get_db()
            rows = db.execute("PRAGMA table_info(temp_emails)").fetchall()

        columns = {row["name"] for row in rows}
        self.assertIn("mailbox_type", columns)
        self.assertIn("visible_in_ui", columns)
        self.assertIn("source", columns)
        self.assertIn("prefix", columns)
        self.assertIn("domain", columns)
        self.assertIn("task_token", columns)
        self.assertIn("consumer_key", columns)
        self.assertIn("caller_id", columns)
        self.assertIn("task_id", columns)
        self.assertIn("finished_at", columns)

    def test_temp_email_frontend_references_options_endpoint(self):
        client = self.app.test_client()
        self._login(client)
        js = self._get_text(client, "/static/js/features/temp_emails.js")
        self.assertIn("/api/temp-emails/options", js)
        self.assertIn("tempEmailOptionsStatus", self._get_text(client, "/"))
        self.assertIn("域名配置加载失败", js)
        self.assertIn("status: 'error'", js)

    def test_temp_email_frontend_exposes_send_and_sent_item_controls(self):
        client = self.app.test_client()
        self._login(client)
        index_html = self._get_text(client, "/")
        temp_js = self._get_text(client, "/static/js/features/temp_emails.js")

        for element_id in (
            "tempEmailInboxTab",
            "tempEmailSentTab",
            "tempEmailComposeBtn",
            "tempEmailReplyBtn",
            "tempEmailClearSentBtn",
            "tempEmailSentDeleteBtn",
        ):
            self.assertIn(f'id="{element_id}"', index_html)
        # 回复按钮位于删除按钮左侧
        self.assertLess(
            index_html.index('id="tempEmailReplyBtn"'),
            index_html.index('id="tempEmailInboxDeleteBtn"'),
        )
        self.assertIn("function switchTempEmailView(mode)", temp_js)
        self.assertIn("function openTempEmailCompose()", temp_js)
        self.assertIn("function replyTempEmailMessage()", temp_js)
        self.assertIn("async function loadTempEmailSentMessages(email)", temp_js)
        self.assertIn("/sent?limit=100&offset=0", temp_js)
        self.assertIn("tempEmailViewMode !== 'inbox'", temp_js)

    def test_settings_page_does_not_expose_legacy_gptmail_field_name(self):
        client = self.app.test_client()
        self._login(client)
        index_html = self._get_text(client, "/")

        self.assertNotIn("gptmail_api_key", index_html)
        self.assertNotIn("gptmailConfigPanel", index_html)
        self.assertNotIn("legacy_bridge", index_html)
        self.assertNotIn("GPTMail", index_html)

    def test_temp_email_frontend_uses_temp_email_extract_endpoint(self):
        client = self.app.test_client()
        groups_js = self._get_text(client, "/static/js/features/groups.js")
        temp_js = self._get_text(client, "/static/js/features/temp_emails.js")
        emails_js = self._get_text(client, "/static/js/features/emails.js")
        combined = groups_js + "\n" + temp_js + "\n" + emails_js

        self.assertIn("/api/temp-emails/", combined)
        self.assertIn("/verification", combined)
        self.assertIn("buildVerificationExtractEndpoint", groups_js)
        self.assertIn("source: 'temp'", temp_js)
        self.assertIn("copyVerificationInfo(currentAccount, buttonElement", emails_js)
        self.assertIn("fallbackExtractor", groups_js)

    def test_temp_email_page_has_visible_detail_panel_contract(self):
        client = self.app.test_client()
        self._login(client)
        index_html = self._get_text(client, "/")
        temp_section = re.search(r'id="page-temp-emails".*?(?=id="page-refresh-log")', index_html, re.DOTALL)

        self.assertIsNotNone(temp_section)
        section_html = temp_section.group(0)
        self.assertIn('id="tempEmailDetailSection"', section_html)
        self.assertIn('id="tempEmailDetailToolbar"', section_html)
        self.assertIn('id="tempEmailDetail"', section_html)

    def test_temp_email_detail_handler_targets_temp_detail_panel(self):
        client = self.app.test_client()
        temp_js = self._get_text(client, "/static/js/features/temp_emails.js")

        self.assertIn("showEmailDetailContainer({ source: 'temp' })", temp_js)
        self.assertIn("setEmailDetailToolbarVisibility(true, { source: 'temp' })", temp_js)
        self.assertIn("getEmailDetailRefs({ source: 'temp' })", temp_js)
        self.assertIn("renderEmailDetail(data.email, { source: 'temp' })", temp_js)

    def test_normal_mailbox_selection_resets_method_and_temp_page_no_longer_mutates_it(self):
        client = self.app.test_client()
        accounts_js = self._get_text(client, "/static/js/features/accounts.js")
        temp_js = self._get_text(client, "/static/js/features/temp_emails.js")

        self.assertIn("currentMethod = 'graph';", accounts_js)
        self.assertNotIn("currentMethod = 'temp-mail'", temp_js)

    def test_temp_email_frontend_removes_gptmail_branding_from_temp_email_page(self):
        client = self.app.test_client()
        js = self._get_text(client, "/static/js/features/temp_emails.js")
        self.assertNotIn("currentMethod = 'gptmail'", js)
        self.assertNotIn("methodTag.textContent = 'GPTMail'", js)


class TempMailFrontendHelperBehaviorTests(unittest.TestCase):
    def test_build_verification_extract_endpoint_routes_temp_and_normal_mailboxes(self):
        if shutil.which("node") is None:
            self.skipTest("node is not installed")

        repo_root = Path(__file__).resolve().parents[1]
        groups_js_path = repo_root / "static" / "js" / "features" / "groups.js"
        self.assertTrue(groups_js_path.exists(), f"missing {groups_js_path}")

        node_script = r"""
const fs = require('fs');
const vm = require('vm');

const filePath = process.argv[2] || process.argv[1];
const code = fs.readFileSync(filePath, 'utf8');
const match = code.match(/function buildVerificationExtractEndpoint\(email, options = \{\}\) \{[\s\S]*?\n        \}/);
if (!match) {
  throw new Error('buildVerificationExtractEndpoint definition not found');
}

const context = {};
vm.createContext(context);
vm.runInContext(`${match[0]}\nthis.buildVerificationExtractEndpoint = buildVerificationExtractEndpoint;`, context, { filename: filePath });

if (typeof context.buildVerificationExtractEndpoint !== 'function') {
  throw new Error('buildVerificationExtractEndpoint is not executable');
}

const tempResult = context.buildVerificationExtractEndpoint('demo+1@test.example', { source: 'temp-mail' });
if (tempResult !== '/api/temp-emails/demo%2B1%40test.example/verification') {
  throw new Error(`unexpected temp endpoint: ${tempResult}`);
}

const normalResult = context.buildVerificationExtractEndpoint('demo+1@test.example', { source: 'outlook' });
if (normalResult !== '/api/emails/demo%2B1%40test.example/verification') {
  throw new Error(`unexpected normal endpoint: ${normalResult}`);
}

const defaultResult = context.buildVerificationExtractEndpoint('demo+1@test.example');
if (defaultResult !== '/api/emails/demo%2B1%40test.example/verification') {
  throw new Error(`unexpected default endpoint: ${defaultResult}`);
}

process.stdout.write('OK');
"""

        result = subprocess.run(
            ["node", "-e", node_script, "--", str(groups_js_path)],
            capture_output=True,
            text=True,
            check=False,
        )

        self.assertEqual(
            result.returncode,
            0,
            msg=f"node stdout:\n{result.stdout}\nnode stderr:\n{result.stderr}",
        )
