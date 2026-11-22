from __future__ import annotations

import unittest

from tests._import_app import clear_login_attempts, import_web_app_module


class TempMailProviderFactoryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.module = import_web_app_module()
        cls.app = cls.module.app

    def setUp(self):
        with self.app.app_context():
            clear_login_attempts()
            from outlook_web.repositories import settings as settings_repo

            settings_repo.set_setting("temp_mail_provider", "cloudflare_temp_mail")

    def test_factory_returns_provider_from_formal_settings(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_cf import CloudflareTempMailProvider
            from outlook_web.services.temp_mail_provider_factory import get_temp_mail_provider

            provider = get_temp_mail_provider()

        self.assertIsInstance(provider, CloudflareTempMailProvider)
        self.assertEqual(provider.provider_name, "cloudflare_temp_mail")

    def test_factory_rejects_removed_legacy_provider_names(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_factory import TempMailProviderFactoryError, get_temp_mail_provider

            for legacy_name in ("legacy_gptmail", "legacy_bridge", "custom_domain_temp_mail"):
                with self.subTest(provider=legacy_name):
                    with self.assertRaises(TempMailProviderFactoryError) as ctx:
                        get_temp_mail_provider(legacy_name)
                    self.assertEqual(ctx.exception.code, "TEMP_MAIL_PROVIDER_INVALID")

    def test_factory_rejects_invalid_provider_name(self):
        with self.app.app_context():
            from outlook_web.services.temp_mail_provider_factory import TempMailProviderFactoryError, get_temp_mail_provider

            with self.assertRaises(TempMailProviderFactoryError) as ctx:
                get_temp_mail_provider("unknown-provider")

        self.assertEqual(ctx.exception.code, "TEMP_MAIL_PROVIDER_INVALID")
