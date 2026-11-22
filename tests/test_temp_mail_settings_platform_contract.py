from __future__ import annotations

import unittest

from tests._import_app import clear_login_attempts, import_web_app_module


class TempMailSettingsPlatformContractTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.module = import_web_app_module()
        cls.app = cls.module.app

    def setUp(self):
        with self.app.app_context():
            clear_login_attempts()
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("temp_mail_provider", "cloudflare_temp_mail")
            settings_repo.set_setting("cf_worker_base_url", "https://platform-settings.test")
            settings_repo.set_setting("cf_worker_admin_key", "platform-secret")
            settings_repo.set_setting(
                "cf_worker_domains",
                '[{"name":"settings-platform.test","enabled":true}]',
            )
            settings_repo.set_setting("cf_worker_default_domain", "settings-platform.test")
            settings_repo.set_setting(
                "cf_worker_prefix_rules",
                '{"min_length":2,"max_length":20,"pattern":"^[a-z0-9-]+$"}',
            )

    def _login(self, client):
        resp = client.post("/login", json={"password": "testpass123"})
        self.assertEqual(resp.status_code, 200)

    def test_get_settings_exposes_cf_worker_fields_without_legacy_gptmail_fields(self):
        client = self.app.test_client()
        self._login(client)

        resp = client.get("/api/settings")

        self.assertEqual(resp.status_code, 200)
        settings = resp.get_json()["settings"]
        self.assertEqual(settings["temp_mail_provider"], "cloudflare_temp_mail")
        self.assertEqual(settings["temp_mail_provider_label"], "temp_mail")
        self.assertEqual(settings["cf_worker_base_url"], "https://platform-settings.test")
        self.assertTrue(settings["cf_worker_admin_key_set"])
        self.assertNotIn("gptmail_api_key_set", settings)
        self.assertNotIn("temp_mail_api_key_set", settings)
        self.assertEqual(settings["cf_worker_domains"][0]["name"], "settings-platform.test")

    def test_put_empty_cf_worker_admin_key_does_not_clear_existing_value(self):
        client = self.app.test_client()
        self._login(client)

        resp = client.put("/api/settings", json={"cf_worker_admin_key": ""})

        self.assertEqual(resp.status_code, 200)
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_setting("cf_worker_admin_key"), "platform-secret")

    def test_cf_worker_admin_key_is_stored_encrypted_and_decrypted_on_read(self):
        client = self.app.test_client()
        self._login(client)

        resp = client.put("/api/settings", json={"cf_worker_admin_key": "encrypted-platform-secret"})
        self.assertEqual(resp.status_code, 200)

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            raw = settings_repo.get_setting("cf_worker_admin_key")
            value = settings_repo.get_cf_worker_admin_key()

        self.assertTrue(raw.startswith("enc:"))
        self.assertEqual(value, "encrypted-platform-secret")

    def test_runtime_provider_selection_matches_saved_formal_provider(self):
        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo
            from outlook_web.services.temp_mail_provider_factory import get_temp_mail_provider

            provider = get_temp_mail_provider()
            self.assertEqual(settings_repo.get_temp_mail_provider(), "cloudflare_temp_mail")
            self.assertEqual(provider.provider_name, "cloudflare_temp_mail")

    def test_put_rejects_invalid_and_legacy_temp_mail_provider_before_runtime(self):
        client = self.app.test_client()
        self._login(client)

        for invalid_provider in ("unknown-provider", "legacy_bridge", "custom_domain_temp_mail"):
            with self.subTest(provider=invalid_provider):
                resp = client.put("/api/settings", json={"temp_mail_provider": invalid_provider})

                self.assertEqual(resp.status_code, 400)
                data = resp.get_json()
                self.assertFalse(data["success"])
                self.assertEqual(data["error"]["code"], "TEMP_MAIL_PROVIDER_INVALID")

        with self.app.app_context():
            from outlook_web.repositories import settings as settings_repo

            self.assertEqual(settings_repo.get_setting("temp_mail_provider"), "cloudflare_temp_mail")

    def test_db_init_migrates_legacy_provider_and_cleans_obsolete_gptmail_keys(self):
        with self.app.app_context():
            from outlook_web.db import get_db, init_db
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("temp_mail_provider", "legacy_bridge")
            settings_repo.set_setting("gptmail_api_key", "old-key")
            settings_repo.set_setting("temp_mail_api_base_url", "https://old.example")
            settings_repo.set_setting("temp_mail_api_key", "old-temp-key")
            settings_repo.set_setting("temp_mail_domains", '[{"name":"old.test"}]')
            settings_repo.set_setting("temp_mail_default_domain", "old.test")
            settings_repo.set_setting("temp_mail_prefix_rules", '{"min_length":1}')

            init_db()

            db = get_db()
            self.assertEqual(settings_repo.get_setting("temp_mail_provider"), "cloudflare_temp_mail")
            remaining = db.execute("""
                SELECT key FROM settings
                WHERE key IN (
                    'gptmail_api_key',
                    'temp_mail_api_base_url',
                    'temp_mail_api_key',
                    'temp_mail_domains',
                    'temp_mail_default_domain',
                    'temp_mail_prefix_rules'
                )
                """).fetchall()
            self.assertEqual([row["key"] for row in remaining], [])
