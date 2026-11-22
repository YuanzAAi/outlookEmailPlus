"""ZER-90：统一验证码提取模块测试。"""

from __future__ import annotations

import unittest

from outlook_web.services.verification_code_extraction import (
    VerificationInput,
    VerificationPolicy,
    apply_confidence_gate,
    extract_verification,
    extract_verification_from_email_dict,
)


class VerificationCodeExtractionModuleTests(unittest.TestCase):
    def test_extract_lowercase_alphanumeric_code_with_policy_length(self):
        email = VerificationInput(subject="Your verification code", body="Your verification code is ab12cd")
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "ab12cd")
        self.assertEqual(result.get("code_confidence"), "high")

    def test_extract_preserves_mixed_case(self):
        email = VerificationInput(body="Your verification code is Ab12Cd")
        policy = VerificationPolicy(code_length="6-6")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "Ab12Cd")

    def test_extract_japanese_chatgpt_code_from_body_preview(self):
        email = VerificationInput(
            subject="ChatGPT の一時的な認証コード",
            body_preview="この一時検証コードを入力して続行してください: 123456",
        )
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "123456")
        self.assertEqual(result.get("code_confidence"), "high")

    def test_extract_unique_structured_code_without_language_keyword(self):
        email = VerificationInput(
            subject="إشعار تسجيل الدخول",
            body="أدخل الرقم المؤقت التالي للمتابعة: 654321. تنتهي صلاحيته قريبًا.",
        )
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "654321")
        self.assertEqual(result.get("code_confidence"), "high")

    def test_extract_code_adjacent_to_non_latin_text(self):
        email = VerificationInput(subject="通知", body="临时号码123456")
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "123456")
        self.assertEqual(result.get("code_confidence"), "high")

    def test_business_reference_number_remains_low_confidence(self):
        email = VerificationInput(subject="Order update", body="Order number: 445566.")
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "445566")
        self.assertEqual(result.get("code_confidence"), "low")

    def test_plain_report_number_remains_low_confidence(self):
        email = VerificationInput(subject="System Report", body="There are 445566 active users this quarter.")
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "445566")
        self.assertEqual(result.get("code_confidence"), "low")

    def test_multiple_structured_numbers_remain_low_confidence(self):
        email = VerificationInput(subject="إشعار", body="المرجع: 123456، والطلب: 654321.")
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "123456")
        self.assertEqual(result.get("code_confidence"), "low")

    def test_url_token_remains_low_confidence(self):
        email = VerificationInput(
            subject="Account notice",
            body="Continue at https://example.com/session?token=AB1234",
        )
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "AB1234")
        self.assertEqual(result.get("code_confidence"), "low")

    def test_extract_preview_when_graph_body_is_empty(self):
        result = extract_verification_from_email_dict(
            {
                "subject": "ChatGPT の一時的な認証コード",
                "bodyPreview": "この一時検証コードを入力してください: 123456",
            },
            code_length="6-6",
            code_source="all",
        )

        self.assertEqual(result.get("verification_code"), "123456")
        self.assertEqual(result.get("code_confidence"), "high")

    def test_extract_body_code_before_verification_url_token(self):
        """正文验证码应优先于验证 URL 路径中的账号标识。"""
        result = extract_verification_from_email_dict(
            {
                "subject": "Your GitHub launch code",
                "bodyPreview": (
                    "Continue signing up by entering the code below:\n"
                    "70084349\n"
                    "Paste the following link into your browser:\n"
                    "https://github.com/account_verifications/confirm/"
                    "c07770cf-f3f3-4317-a009-66f0e64e6015/70084349"
                ),
            },
            code_length="4-8",
            code_source="all",
        )

        self.assertEqual(result.get("verification_code"), "70084349")
        self.assertEqual(result.get("code_confidence"), "high")

    def test_extract_html_ignores_css_color_and_keeps_hyphen_code(self):
        email = VerificationInput(
            subject="Verification",
            body_html=(
                "<html><head><style>.title { color: #333333; }</style></head><body>"
                "<p>Your verification code is 84A-KMN</p>"
                "</body></html>"
            ),
        )
        policy = VerificationPolicy(code_length="6-6", code_source="all")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "84A-KMN")
        self.assertEqual(result.get("code_confidence"), "high")

    def test_apply_confidence_gate_strips_low_confidence_code(self):
        raw = {
            "verification_code": "123456",
            "verification_link": None,
            "code_confidence": "low",
            "link_confidence": "low",
        }
        gated = apply_confidence_gate(raw, enforce_mutual_exclusion=False)
        self.assertIsNone(gated.get("verification_code"))

    def test_expected_field_code_filters_link(self):
        email = VerificationInput(
            body="Your verification code is 123456 https://example.com/verify",
        )
        policy = VerificationPolicy(code_length="6-6", expected_field="code")

        result = extract_verification(email, policy)

        self.assertEqual(result.get("verification_code"), "123456")
        self.assertIsNone(result.get("verification_link"))
        self.assertEqual(result.get("formatted"), "123456")

    def test_legacy_wrapper_matches_unified_extractor(self):
        email = {
            "subject": "Validate your email",
            "body": "Please use the code below to validate your email address.\n\n84A-KMN",
        }

        unified = extract_verification(VerificationInput.from_email_dict(email), VerificationPolicy())
        legacy = extract_verification_from_email_dict(email)

        self.assertEqual(legacy.get("verification_code"), unified.get("verification_code"))
        self.assertEqual(legacy.get("code_confidence"), unified.get("code_confidence"))

    def test_openai_new_signin_alert_with_codex_does_not_extract_year(self):
        """OpenAI 登录提醒含 App: Codex 与 November 22, 2026，不应误提 2026。"""
        email = {
            "subject": "New sign-in to your OpenAI account",
            "body": (
                "Hello,\n\n"
                "We noticed a new sign-in to your OpenAI account.\n\n"
                "App: Codex\n\n"
                "Time: November 22, 2026 at 2:20 AM (EST)\n\n"
                "Approximate location: Columbus, US\n\n"
                "Device: Chrome on Windows\n\n"
                "If this was you, no action is needed.\n"
                "If you don't recognize this activity, please review your account security right away.\n\n"
                "Best,\nOpenAI\n"
                "If you have any questions please contact us through our help center"
            ),
        }

        for code_length in ("4-8", "6-6", None):
            result = extract_verification_from_email_dict(
                email,
                code_length=code_length,
                code_source="all",
                enforce_mutual_exclusion=False,
            )
            self.assertIsNone(result.get("verification_code"), f"code_length={code_length}")
            self.assertEqual(result.get("code_confidence"), "low", f"code_length={code_length}")
            gated = apply_confidence_gate(result, enforce_mutual_exclusion=False)
            self.assertIsNone(gated.get("verification_code"))

    def test_openai_chatgpt_temporary_login_code_still_extracted(self):
        """ChatGPT 中文临时验证码邮件应持续准确提取。"""
        email = {
            "subject": "你的临时 ChatGPT 登录代码",
            "body": "ChatGPT\n\n输入此临时验证码以继续：\n\n487765\n\n如果你无意登录 ChatGPT，请忽略此邮件。",
        }

        for code_length in ("4-8", "6-6", None):
            result = extract_verification_from_email_dict(email, code_length=code_length, code_source="all")
            self.assertEqual(result.get("verification_code"), "487765")
            self.assertEqual(result.get("code_confidence"), "high")

    def test_standalone_code_word_adjacent_to_date_or_copyright_does_not_extract_year(self):
        """正文出现独立词 Code（如 Claude Code / VS Code）紧邻日期或版权年份时，不应误提年份。"""
        cases = [
            {
                "subject": "New sign-in to your account",
                "body": "App: Claude Code\nTime: November 22, 2026 at 2:20 AM (EST)",
            },
            {
                "subject": "Visual Studio Code sign-in",
                "body": "Sign-in detected on 2026-11-22 from Windows.",
            },
            {
                "subject": "Account activity",
                "body": "Review your code settings. Copyright © 2026 Example Inc.",
            },
            {
                "subject": "安全通知",
                "body": "你的 code 服务登录时间为 2026年11月22日 15:20。",
            },
            {
                "subject": "Policy update",
                "body": "Code of Conduct (2025-2026) is now effective.",
            },
            {
                "subject": "Meeting reminder",
                "body": "Code review starts at 1430 hours UTC. Budget $2026.",
            },
        ]

        for email in cases:
            result = extract_verification_from_email_dict(email, code_length="4-8", code_source="all")
            self.assertIsNone(result.get("verification_code"), f"unexpected match for {email}")
            self.assertEqual(result.get("code_confidence"), "low", f"unexpected confidence for {email}")

    def test_non_verification_code_compounds_and_substrings_stay_low_confidence(self):
        """非验证复合词与词内子串（postcode/laptop/zip code/error code）不应获得 high 置信度。"""
        cases = [
            {"subject": "Shipping", "body": "Delivery postcode 43215 confirmed."},
            {"subject": "Support", "body": "Your laptop 987654 order has shipped."},
            {"subject": "Address", "body": "Zip code: 43215 for Columbus, US."},
            {"subject": "Alert", "body": "Error code: 5002 occurred during sync."},
            {"subject": "Promo", "body": "Use discount code SAVE2026 at checkout."},
        ]

        for email in cases:
            result = extract_verification_from_email_dict(email, code_length="4-8", code_source="all")
            self.assertEqual(result.get("code_confidence"), "low", f"unexpected high confidence for {email}")

    def test_real_four_digit_and_passcode_and_glued_codes_still_extracted(self):
        """真实 4 位验证码（含 1234/2026）、passcode、粘连格式及订单号前置场景仍应高置信提取。"""
        cases = [
            ({"subject": "Verify", "body": "Your verification code is 1234."}, "1234"),
            ({"subject": "Verify", "body": "Your verification code is 2026."}, "2026"),
            ({"subject": "Sign in", "body": "Your one-time passcode is 487765."}, "487765"),
            ({"subject": "Verify", "body": "Code:123456"}, "123456"),
            ({"subject": "Verify", "body": "OTP-654321"}, "654321"),
            ({"subject": "Verify", "body": "验证码123456"}, "123456"),
            (
                {"subject": "Verify", "body": "Order #999999 confirmed. Your verification code is 123456."},
                "123456",
            ),
        ]

        for email, expected in cases:
            result = extract_verification_from_email_dict(email, code_length="4-8", code_source="all")
            self.assertEqual(result.get("verification_code"), expected, f"failed for {email}")
            self.assertEqual(result.get("code_confidence"), "high", f"failed confidence for {email}")

    def test_has_verification_signal_skips_plain_openai_signin_alert(self):
        """OpenAI 普通登录提醒不含验证语义，不应触发远程 AI 回退。"""
        from outlook_web.services.verification_code_extraction import has_verification_signal

        email = {
            "subject": "New sign-in to your OpenAI account",
            "body_html": (
                "<p>We noticed a new sign-in to your OpenAI account.</p>"
                "<p>App: Codex</p>"
                "<p>Time: November 22, 2026 at 2:20 AM (EST)</p>"
            ),
        }
        self.assertFalse(has_verification_signal(email, {"verification_code": None, "verification_link": None}))


if __name__ == "__main__":
    unittest.main()
