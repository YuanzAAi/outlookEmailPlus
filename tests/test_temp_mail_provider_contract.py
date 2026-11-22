from __future__ import annotations

import unittest
from unittest.mock import MagicMock, patch

from tests._import_app import clear_login_attempts, import_web_app_module


class TempMailProviderContractTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.module = import_web_app_module()
        cls.app = cls.module.app

    def setUp(self):
        with self.app.app_context():
            clear_login_attempts()
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("temp_mail_provider", "cloudflare_temp_mail")
            settings_repo.set_setting("cf_worker_base_url", "https://cf-contract.example.workers.dev")
            settings_repo.set_setting("cf_worker_admin_key", "contract-admin-key")
            settings_repo.set_setting(
                "cf_worker_domains",
                '[{"name":"provider-contract.test","enabled":true}]',
            )
            settings_repo.set_setting("cf_worker_default_domain", "provider-contract.test")
            settings_repo.set_setting(
                "cf_worker_prefix_rules",
                '{"min_length":1,"max_length":16,"pattern":"^[a-z0-9-]+$"}',
            )

    def test_get_options_exposes_runtime_provider_and_formal_label(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

            provider = CloudflareTempMailProvider()
            options = provider.get_options()

        self.assertEqual(options["provider"], "cloudflare_temp_mail")
        self.assertEqual(options["provider_name"], "cloudflare_temp_mail")
        self.assertEqual(options["provider_label"], "cloudflare_temp_mail")
        self.assertEqual(options["domains"][0]["name"], "provider-contract.test")

    def test_create_mailbox_returns_internal_meta_contract(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

            provider = CloudflareTempMailProvider()
            mock_resp = MagicMock()
            mock_resp.ok = True
            mock_resp.json.return_value = {
                "address": "demo@provider-contract.test",
                "jwt": "jwt-contract-1",
                "address_id": "42",
            }
            with patch.object(provider, "_request", return_value=mock_resp):
                result = provider.create_mailbox(prefix="demo", domain="provider-contract.test")

        self.assertTrue(result["success"])
        self.assertEqual(result["email"], "demo@provider-contract.test")
        self.assertEqual(result["meta"]["provider_name"], "cloudflare_temp_mail")
        self.assertEqual(result["meta"]["provider_jwt"], "jwt-contract-1")
        self.assertEqual(result["meta"]["provider_mailbox_id"], "42")

    def test_mailbox_first_read_methods_accept_descriptor(self):
        mailbox = {
            "email": "demo@provider-contract.test",
            "meta": {
                "provider_name": "cloudflare_temp_mail",
                "provider_jwt": "jwt-contract-1",
                "provider_mailbox_id": "42",
            },
        }
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider

            provider = CloudflareTempMailProvider()
            list_resp = MagicMock(ok=True, status_code=200)
            list_resp.json.return_value = {"results": []}
            detail_resp = MagicMock(ok=True, status_code=200)
            detail_resp.json.return_value = {
                "id": 1,
                "source": "sender@example.com",
                "subject": "Test",
                "text": "Body",
                "html": "",
                "created_at": "2026-07-20T00:00:00Z",
            }
            ok_resp = MagicMock(ok=True, status_code=200)
            with patch.object(provider, "_request", return_value=list_resp):
                self.assertEqual(provider.list_messages(mailbox), [])
            with patch.object(provider, "_request", return_value=detail_resp):
                detail = provider.get_message_detail(mailbox, "cf_1")
                self.assertEqual(detail["id"], "cf_1")
            with patch.object(provider, "_request", return_value=ok_resp):
                self.assertTrue(provider.delete_message(mailbox, "cf_1"))
                self.assertTrue(provider.clear_messages(mailbox))
