"""
统一验证码提取模块（ZER-90）

将验证码候选生成、评分、门控收敛为单一服务，供 Web API、External API、
简洁模式摘要及旧版 verification_extractor 兼容层共用。
"""

from __future__ import annotations

import html
import re
from dataclasses import dataclass, field
from html.parser import HTMLParser
from typing import Any, Dict, List, Optional

# 关键词仅作为快速高置信度信号；结构化唯一候选不依赖邮件语言。
VERIFICATION_KEYWORDS = [
    "验证码",
    "code",
    "验证",
    "verification",
    "OTP",
    "动态码",
    "校验码",
    "verify code",
    "confirmation code",
    "security code",
    "验证码是",
    "your code",
    "code is",
    "激活码",
    "短信验证码",
    "認証コード",
    "検証コード",
    "passcode",
]

# 仅针对裸关键词 "code" 的明确非验证复合词，避免 "zip code" / "error code" / "discount code" 误判
_NON_VERIFICATION_CODE_PREFIXES = (
    "zip",
    "postal",
    "area",
    "country",
    "error",
    "status",
    "exit",
    "http",
    "response",
    "source",
    "qr",
    "bar",
    "color",
    "colour",
    "dress",
    "discount",
    "promo",
    "promotional",
    "coupon",
    "voucher",
    "product",
    "item",
    "order",
    "tracking",
    "reference",
    "swift",
    "sort",
    "routing",
)
_NON_VERIFICATION_CODE_PREFIX_RE = re.compile(
    rf"(?:^|[^a-z])(?:{'|'.join(_NON_VERIFICATION_CODE_PREFIXES)})[\s_-]+$",
    re.IGNORECASE,
)
_NON_VERIFICATION_CODE_SUFFIX_RE = re.compile(r"^\s+of\s+conduct\b", re.IGNORECASE)

_MONTH_PATTERN = (
    r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|"
    r"jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
)
_YEAR_BEFORE_MONTH_RE = re.compile(
    rf"(?:^|[^a-z]){_MONTH_PATTERN}\.?(?:\s+\d{{1,2}}(?:st|nd|rd|th)?)?\s*,?\s*$",
    re.IGNORECASE,
)
_YEAR_AFTER_MONTH_RE = re.compile(rf"^\s*,?\s*{_MONTH_PATTERN}\.?\b", re.IGNORECASE)
_YEAR_NUMERIC_AFTER_RE = re.compile(r"^[-/.]\d{1,2}[-/.]\d{1,2}(?!\d)")
_YEAR_NUMERIC_BEFORE_RE = re.compile(r"(?<!\d)\d{1,2}[-/.]\d{1,2}[-/.]$")
_YEAR_CJK_AFTER_RE = re.compile(r"^\s*[年년]")
_YEAR_COPYRIGHT_BEFORE_RE = re.compile(
    r"(?:©|\(c\)|copyright(?:\s*(?:©|\(c\)))?|版权所有)\s*(?:(?:19|20)\d{2}\s*[-–—]\s*)?$",
    re.IGNORECASE,
)
_YEAR_TIME_OR_TZ_AFTER_RE = re.compile(
    r"^(?:,?\s+(?:at\s+)?\d{1,2}:\d{2}|\s+(?:utc|gmt|est|edt|cst|cdt|mst|mdt|pst|pdt|cet|cest|jst|kst|ist|bst)\b)",
    re.IGNORECASE,
)
_YEAR_RANGE_BEFORE_RE = re.compile(r"(?<!\d)(?:19|20)\d{2}\s*[-–—]\s*$")
_YEAR_RANGE_AFTER_RE = re.compile(r"^\s*[-–—]\s*(?:19|20)\d{2}(?!\d)")
_MILITARY_TIME_AFTER_RE = re.compile(
    r"^\s*(?:hours?|hrs?|utc|gmt|est|edt|cst|cdt|mst|mdt|pst|pdt)\b",
    re.IGNORECASE,
)
_CURRENCY_BEFORE_RE = re.compile(r"[$€£¥₩]\s*$")
_UNIT_AFTER_RE = re.compile(
    r"^\s*(?:%|(?:px|em|rem|pt|ms|mb|gb|kb|tb|mhz|ghz|usd|eur|cny|rmb|jpy|gbp)\b)",
    re.IGNORECASE,
)
_IMMEDIATE_NON_VERIFICATION_LABEL_RE = re.compile(
    r"(?:^|[\s,:(（\[【])"
    r"(?:order|invoice|reference|tracking|ticket|receipt|transaction|item|product)"
    r"(?:\s+(?:no\.?|num(?:ber)?|id))?\s*[:：#＃-]?\s*$"
    r"|(?:订单号?|发票号?|参考号?|追踪号?|交易号?|编号)\s*[:：#＃-]?\s*$",
    re.IGNORECASE,
)
_SIGNAL_REGEX = re.compile(
    r"\b(?:one[- ]time|passcode|authentication|auth|security\s+code|\d[- ]?digit\s+code)\b",
    re.IGNORECASE,
)

VERIFICATION_PATTERN = r"(?<![A-Z0-9])[A-Z0-9]{4,8}(?![A-Z0-9])"

NON_VERIFICATION_CONTEXT = (
    "order",
    "invoice",
    "reference",
    "tracking",
    "ticket",
    "receipt",
    "transaction",
    "amount",
    "total",
    "users",
    "订单",
    "订单号",
    "参考",
    "追踪",
    "发票",
    "交易",
    "金额",
    "总额",
    "编号",
    "注文",
    "追跡",
    "請求",
    "取引",
    "金額",
    "番号",
)

# 带连字符字母数字验证码，例如 x.ai 的 84A-KMN（左边界同步排除连字符，避免从 2026-11-22 截出 11-22）
HYPHENATED_VERIFICATION_PATTERN = r"(?<![A-Z0-9-])([A-Z0-9]{2,4}-[A-Z0-9]{2,4})(?=$|[^A-Z0-9-]|[A-Z][a-z])"

CODE_CONTEXT_PHRASES = [
    "validate your email",
    "validate your email address",
    "code below",
    "xai account",
    "x.ai",
    "support@x.ai",
    "verification code",
    "confirm your email",
    "verify your email",
    "your code",
    "the code below",
]

LINK_PATTERN = r'https?://[^\s<>"{}|\\^`\[\]]+'

DEFAULT_LINK_KEYWORDS = [
    "verify",
    "confirmation",
    "confirm",
    "activate",
    "validation",
]

LINK_CONTEXT_PHRASES = [
    "verify your email",
    "verify your account",
    "verify your address",
    "confirm your email",
    "confirm your account",
    "confirm your address",
    "activate your email",
    "activate your account",
    "email verification",
    "account verification",
    "验证您的邮箱",
    "验证你的邮箱",
    "验证您的账户",
    "验证你的账户",
    "验证您的账号",
    "验证你的账号",
    "确认您的邮箱",
    "确认你的邮箱",
    "确认您的账户",
    "确认你的账户",
    "激活您的账户",
    "激活你的账户",
    "激活您的邮箱",
    "激活你的邮箱",
    "邮箱验证",
    "账号验证",
    "账户验证",
]


@dataclass
class VerificationPolicy:
    """验证码提取策略。"""

    code_regex: str | None = None
    code_length: str | None = None
    code_source: str = "all"
    prefer_link_keywords: List[str] = field(default_factory=lambda: list(DEFAULT_LINK_KEYWORDS))
    enforce_mutual_exclusion: bool = True
    apply_confidence_gate: bool = False
    expected_field: str | None = None  # code | link | any


@dataclass
class VerificationInput:
    """统一邮件输入：subject / 正文 / HTML 分离，避免直接扫描原始 HTML 样式。"""

    subject: str = ""
    body: str = ""
    body_preview: str = ""
    body_html: str = ""
    html_content: str = ""
    body_content: str = ""
    body_content_type: str = ""

    @classmethod
    def from_email_dict(cls, email: Dict[str, Any]) -> VerificationInput:
        payload = email or {}
        return cls(
            subject=str(payload.get("subject") or "").strip(),
            body=str(payload.get("body") or "").strip(),
            body_preview=str(
                payload.get("body_preview") or payload.get("bodyPreview") or payload.get("content_preview") or ""
            ).strip(),
            body_html=str(payload.get("body_html") or payload.get("html_content") or "").strip(),
            html_content=str(payload.get("html_content") or "").strip(),
            body_content=str(payload.get("bodyContent") or "").strip(),
            body_content_type=str(payload.get("bodyContentType") or "").strip(),
        )

    def as_legacy_email_dict(self) -> Dict[str, Any]:
        return {
            "subject": self.subject,
            "body": self.body,
            "body_preview": self.body_preview,
            "body_html": self.body_html or self.html_content,
            "html_content": self.html_content,
            "bodyContent": self.body_content,
            "bodyContentType": self.body_content_type,
        }


class HTMLTextExtractor(HTMLParser):
    """HTML 转纯文本提取器（跳过 style/script 等不可见节点）。"""

    def __init__(self) -> None:
        super().__init__()
        self.text_parts: List[str] = []
        self._skip_tags = {"style", "script", "head", "meta", "link"}
        self._current_skip = False

    def handle_starttag(self, tag: str, attrs: Any) -> None:
        if tag.lower() in self._skip_tags:
            self._current_skip = True

    def handle_endtag(self, tag: str) -> None:
        if tag.lower() in self._skip_tags:
            self._current_skip = False

    def handle_data(self, data: str) -> None:
        if not self._current_skip and data.strip():
            self.text_parts.append(data.strip())

    def get_text(self) -> str:
        return " ".join(self.text_parts)


def html_to_visible_text(html_content: str) -> str:
    if not html_content:
        return ""
    parser = HTMLTextExtractor()
    try:
        parser.feed(html_content)
        return html.unescape(parser.get_text() or "").strip()
    except Exception:
        return html_content.strip()


def extract_content_text_without_subject(email_input: VerificationInput) -> str:
    if email_input.body:
        return email_input.body

    html_raw = email_input.body_html or email_input.html_content
    if html_raw:
        return html_to_visible_text(html_raw)

    if email_input.body_content:
        if email_input.body_content_type.lower() == "html":
            return html_to_visible_text(email_input.body_content)
        return email_input.body_content

    return email_input.body_preview


def extract_email_text(email: Dict[str, Any]) -> str:
    email_input = VerificationInput.from_email_dict(email)
    content = extract_content_text_without_subject(email_input)
    if content:
        return content
    if email_input.subject:
        return email_input.subject
    return ""


def _parse_code_length(code_length: str) -> tuple[int, int]:
    m = re.match(r"^(\d+)-(\d+)$", str(code_length or "").strip())
    if not m:
        raise ValueError("code_length 参数无效")
    min_len = int(m.group(1))
    max_len = int(m.group(2))
    if min_len <= 0 or max_len <= 0 or min_len > max_len:
        raise ValueError("code_length 参数无效")
    return min_len, max_len


def build_code_regex(*, code_regex: str | None, code_length: str | None) -> re.Pattern[str]:
    if code_regex:
        try:
            return re.compile(code_regex)
        except re.error as exc:
            raise ValueError("code_regex 参数无效") from exc

    if code_length:
        min_len, max_len = _parse_code_length(code_length)
        return re.compile(rf"(?<![A-Za-z0-9])[A-Za-z0-9]{{{min_len},{max_len}}}(?![A-Za-z0-9])")

    return re.compile(r"(?<![A-Za-z0-9])\d{4,8}(?![A-Za-z0-9])")


def _is_valid_code_candidate(value: str) -> bool:
    if not value or not any(char.isdigit() for char in value):
        return False

    if value.isdigit() and len(value) == 4:
        number = int(value)
        if 1900 <= number <= 2100:
            return False
        hour = int(value[:2])
        minute = int(value[2:])
        if 0 <= hour <= 23 and 0 <= minute <= 59:
            return False

    return True


def _collect_valid_code_matches(email_content: str, code_re: re.Pattern[str]) -> List[re.Match[str]]:
    return [match for match in code_re.finditer(email_content) if _is_valid_code_candidate(match.group(0) or "")]


def _is_span_inside_link_or_email(email_content: str, start: int, end: int) -> bool:
    token_start = max(email_content.rfind(separator, 0, start) for separator in (" ", "\t", "\r", "\n")) + 1
    token_ends = [position for separator in (" ", "\t", "\r", "\n") if (position := email_content.find(separator, end)) != -1]
    token_end = min(token_ends) if token_ends else len(email_content)
    token = email_content[token_start:token_end].strip("<>[](){}'\"，。；！？")
    token_lower = token.lower()
    return "://" in token_lower or token_lower.startswith("www.") or "@" in token


def _is_match_inside_link_or_email(email_content: str, match: re.Match[str]) -> bool:
    return _is_span_inside_link_or_email(email_content, match.start(), match.end())


def _is_ascii_alpha(char: str) -> bool:
    return bool(char) and char.isascii() and char.isalpha()


def _is_valid_keyword_occurrence(
    email_content: str,
    content_lower: str,
    pos: int,
    keyword_lower: str,
) -> bool:
    end_pos = pos + len(keyword_lower)
    if _is_ascii_alpha(keyword_lower[0]) and pos > 0 and _is_ascii_alpha(email_content[pos - 1]):
        return False
    if _is_ascii_alpha(keyword_lower[-1]) and end_pos < len(email_content) and _is_ascii_alpha(email_content[end_pos]):
        return False
    if _is_span_inside_link_or_email(email_content, pos, end_pos):
        return False

    if keyword_lower == "code":
        before = content_lower[max(0, pos - 24) : pos]
        after = content_lower[end_pos : min(len(content_lower), end_pos + 24)]
        if _NON_VERIFICATION_CODE_PREFIX_RE.search(before) or _NON_VERIFICATION_CODE_SUFFIX_RE.search(after):
            return False
    return True


def _iter_keyword_positions(email_content: str, content_lower: str, keyword_lower: str) -> List[int]:
    if not keyword_lower:
        return []
    positions: List[int] = []
    search_from = 0
    step = max(len(keyword_lower), 1)
    while search_from < len(email_content):
        pos = content_lower.find(keyword_lower, search_from)
        if pos == -1:
            break
        if _is_valid_keyword_occurrence(email_content, content_lower, pos, keyword_lower):
            positions.append(pos)
        search_from = pos + step
    return positions


def _is_non_code_contextual_match(email_content: str, match: re.Match[str]) -> bool:
    if _is_match_inside_link_or_email(email_content, match):
        return True

    value = match.group(0) or ""
    start = match.start()
    end = match.end()
    before = email_content[max(0, start - 32) : start]
    after = email_content[end : min(len(email_content), end + 32)]

    if value.isdigit():
        if _CURRENCY_BEFORE_RE.search(before) or _UNIT_AFTER_RE.search(after):
            return True

        if len(value) == 4:
            number = int(value)
            if 1900 <= number <= 2100 and (
                _YEAR_NUMERIC_AFTER_RE.search(after)
                or _YEAR_NUMERIC_BEFORE_RE.search(before)
                or _YEAR_CJK_AFTER_RE.search(after)
                or _YEAR_BEFORE_MONTH_RE.search(before)
                or _YEAR_AFTER_MONTH_RE.search(after)
                or _YEAR_COPYRIGHT_BEFORE_RE.search(before)
                or _YEAR_TIME_OR_TZ_AFTER_RE.search(after)
                or _YEAR_RANGE_BEFORE_RE.search(before)
                or _YEAR_RANGE_AFTER_RE.search(after)
            ):
                return True

            hour = int(value[:2])
            minute = int(value[2:])
            if 0 <= hour <= 23 and 0 <= minute <= 59 and _MILITARY_TIME_AFTER_RE.search(after):
                return True

    clause_before = re.split(r"[\r\n.!?;。！？；]", before)[-1]
    if _IMMEDIATE_NON_VERIFICATION_LABEL_RE.search(clause_before):
        return True

    return False


def has_verification_signal(email_obj: Dict[str, Any], extracted: Dict[str, Any]) -> bool:
    """仅让含验证语义的候选进入 AI，普通邮件不触发远程请求。"""
    if extracted.get("verification_code") or extracted.get("verification_link"):
        return True

    email_input = VerificationInput.from_email_dict(email_obj)
    content = extract_content_text_without_subject(email_input)
    combined = f"{email_input.subject} {content}".strip()
    if not combined:
        return False

    combined_lower = combined.casefold()
    # 单独的 generic "code"/"验证" 太宽，会把代码评审、订单编号等普通邮件送进 AI。
    weak_keywords = {"code", "验证"}
    strong_signals = tuple(
        str(signal or "").strip().casefold()
        for signal in (*VERIFICATION_KEYWORDS, *CODE_CONTEXT_PHRASES, *LINK_CONTEXT_PHRASES)
        if str(signal or "").strip().casefold() not in weak_keywords
    )
    for signal in strong_signals:
        if signal and _iter_keyword_positions(combined, combined_lower, signal):
            return True

    return bool(_SIGNAL_REGEX.search(combined_lower))


def _has_non_verification_context(email_content: str, match: re.Match[str]) -> bool:
    context = email_content[max(0, match.start() - 48) : match.start()].casefold()
    return any(phrase.casefold() in context for phrase in NON_VERIFICATION_CONTEXT)


def _is_structured_unique_code_candidate(
    email_content: str,
    code_re: re.Pattern[str],
    candidate: str,
) -> bool:
    """识别与语言无关的验证码排版：唯一候选、独立行、边缘或强分隔符包围。"""
    matches = [
        match
        for match in _collect_valid_code_matches(email_content, code_re)
        if not _is_match_inside_link_or_email(email_content, match)
    ]
    unique_values = {str(match.group(0) or "").casefold() for match in matches}
    if len(unique_values) != 1 or candidate.casefold() not in unique_values:
        return False

    if not candidate.isalnum():
        return False

    edge_chars = " \t\r:：=#＃()（）[]【】<>《》'\"“”‘’.,，。!！?？;；-–—"
    paired_delimiters = {"(": ")", "（": "）", "[": "]", "【": "】", "<": ">", "《": "》"}
    suffix_delimiters = ".,;:!?。 ，；：！？)]）】>》".replace(" ", "")

    for match in matches:
        before = email_content[: match.start()]
        after = email_content[match.end() :]
        line_start = before.rfind("\n") + 1
        line_end = email_content.find("\n", match.end())
        if line_end == -1:
            line_end = len(email_content)
        line = email_content[line_start:line_end].strip()
        if line.strip(edge_chars).casefold() == candidate.casefold():
            return True

        before_trimmed = before.rstrip()
        after_trimmed = after.lstrip()
        ascii_alnum = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
        before_boundary = not before_trimmed or before_trimmed[-1] not in ascii_alnum
        after_boundary = not after_trimmed or after_trimmed[0] not in ascii_alnum
        if (
            len(candidate) >= 6
            and (not before_trimmed or not after_trimmed)
            and before_boundary
            and after_boundary
            and not _has_non_verification_context(email_content, match)
        ):
            return True

        prefix = before_trimmed[-1:] if before_trimmed else ""
        suffix = after_trimmed[:1] if after_trimmed else ""
        if prefix in paired_delimiters and paired_delimiters[prefix] == suffix:
            return True
        if (
            len(candidate) >= 6
            and prefix in ":：=#＃"
            and (not suffix or suffix in suffix_delimiters)
            and not _has_non_verification_context(email_content, match)
        ):
            return True

    return False


def _is_valid_hyphenated_code(code: str) -> bool:
    if not code or "-" not in code:
        return False

    parts = code.split("-")
    if len(parts) != 2:
        return False
    if not all(part.isalnum() for part in parts):
        return False

    alnum = "".join(parts)
    if not (4 <= len(alnum) <= 10):
        return False
    if parts[0].isdigit() and len(parts[0]) == 4 and 1900 <= int(parts[0]) <= 2100:
        if parts[1].isdigit() and (
            (len(parts[1]) == 4 and 1900 <= int(parts[1]) <= 2100) or (len(parts[1]) == 2 and 1 <= int(parts[1]) <= 12)
        ):
            return False
    if any(c.isdigit() for c in alnum):
        return True
    return len(alnum) >= 6 and all(len(part) >= 3 for part in parts) and alnum.isalpha()


def _has_code_context(email_content: str) -> bool:
    content_lower = email_content.lower()
    return any(phrase.lower() in content_lower for phrase in CODE_CONTEXT_PHRASES)


def _find_hyphenated_code_in_text(text: str) -> Optional[str]:
    if not text:
        return None

    for match in re.finditer(HYPHENATED_VERIFICATION_PATTERN, text, re.IGNORECASE):
        code = match.group(1)
        if _is_valid_hyphenated_code(code) and not _is_span_inside_link_or_email(text, match.start(1), match.end(1)):
            return code
    return None


def smart_extract_hyphenated_verification_code(email_content: str) -> Optional[str]:
    if not email_content:
        return None

    content_lower = email_content.lower()
    for keyword in VERIFICATION_KEYWORDS:
        keyword_lower = keyword.lower()
        for pos in _iter_keyword_positions(email_content, content_lower, keyword_lower):
            start = max(0, pos - 50)
            end = min(len(email_content), pos + len(keyword) + 50)
            for match in re.finditer(HYPHENATED_VERIFICATION_PATTERN, email_content[start:end], re.IGNORECASE):
                code = match.group(1)
                abs_start = start + match.start(1)
                abs_end = start + match.end(1)
                if _is_valid_hyphenated_code(code) and not _is_span_inside_link_or_email(email_content, abs_start, abs_end):
                    return code
    return None


def fallback_extract_hyphenated_verification_code(email_content: str) -> Optional[str]:
    if not email_content or not _has_code_context(email_content):
        return None
    return _find_hyphenated_code_in_text(email_content)


def smart_extract_verification_code(email_content: str) -> Optional[str]:
    if not email_content:
        return None

    code_re = re.compile(VERIFICATION_PATTERN, re.IGNORECASE)
    return smart_extract_code_by_keywords(email_content, code_re) or smart_extract_hyphenated_verification_code(email_content)


def fallback_extract_verification_code(email_content: str) -> Optional[str]:
    if not email_content:
        return None

    code_re = re.compile(VERIFICATION_PATTERN, re.IGNORECASE)
    return fallback_extract_code(email_content, code_re) or fallback_extract_hyphenated_verification_code(email_content)


def smart_extract_code_by_keywords(email_content: str, code_re: re.Pattern[str]) -> Optional[str]:
    if not email_content:
        return None

    content_lower = email_content.lower()
    for keyword in VERIFICATION_KEYWORDS:
        keyword_lower = keyword.lower()
        if not keyword_lower:
            continue

        # 同一关键词可能先出现在主题或链接说明中，不能只看第一次出现。
        # 使用原文坐标校验词边界与非验证码上下文，避免误匹配 Codex/日期/URL。
        for pos in _iter_keyword_positions(email_content, content_lower, keyword_lower):
            start = max(0, pos - 50)
            end = min(len(email_content), pos + len(keyword) + 50)
            for match in code_re.finditer(email_content, start, end):
                value = match.group(0)
                if value and any(c.isdigit() for c in value) and not _is_non_code_contextual_match(email_content, match):
                    return value
    return None


def fallback_extract_code(email_content: str, code_re: re.Pattern[str]) -> Optional[str]:
    if not email_content:
        return None

    matches = _collect_valid_code_matches(email_content, code_re)
    preferred = [match for match in matches if not _is_match_inside_link_or_email(email_content, match)]
    selected = preferred[0] if preferred else (matches[0] if matches else None)
    return str(selected.group(0) or "") if selected else None


def extract_links(email_content: str) -> List[str]:
    if not email_content:
        return []

    cleaned_links = [link.rstrip(".,;:!?)>'\"") for link in re.findall(LINK_PATTERN, email_content, re.IGNORECASE)]
    seen: set[str] = set()
    unique_links: List[str] = []
    for link in cleaned_links:
        if link not in seen:
            seen.add(link)
            unique_links.append(link)
    return unique_links


def pick_preferred_link(links: List[str], prefer_link_keywords: List[str]) -> Optional[str]:
    if not links:
        return None

    keywords = [keyword.lower() for keyword in (prefer_link_keywords or []) if keyword]
    if keywords:
        for keyword in keywords:
            for link in links:
                if keyword in (link or "").lower():
                    return link
    return links[0]


def build_source_text(email_input: VerificationInput, *, code_source: str) -> tuple[str, str]:
    subject = email_input.subject
    content = extract_content_text_without_subject(email_input)
    html_raw = email_input.body_html or email_input.html_content

    source = str(code_source or "all").strip().lower()
    if source == "subject":
        return subject, "subject"
    if source == "content":
        return content, "content"
    if source == "html":
        return (html_to_visible_text(html_raw) if html_raw else ""), "html"
    return f"{subject} {content}".strip(), "all"


def extract_verification_code_from_text(
    source_text: str,
    *,
    code_regex: str | None,
    code_length: str | None,
) -> tuple[Optional[str], str]:
    code_re = build_code_regex(code_regex=code_regex, code_length=code_length)
    caller_directed_code = bool(code_regex)

    verification_code = smart_extract_code_by_keywords(source_text, code_re)
    code_confidence = "high" if verification_code else "low"

    if not verification_code:
        verification_code = fallback_extract_code(source_text, code_re)
        if verification_code and caller_directed_code:
            code_confidence = "high"
        elif verification_code and _is_structured_unique_code_candidate(source_text, code_re, verification_code):
            code_confidence = "high"

    if not verification_code:
        verification_code = smart_extract_hyphenated_verification_code(source_text)
        if verification_code:
            code_confidence = "high"

    if not verification_code:
        verification_code = fallback_extract_hyphenated_verification_code(source_text)
        if verification_code:
            code_confidence = "high"

    return verification_code, code_confidence


def extract_verification(
    email_input: VerificationInput,
    policy: VerificationPolicy | None = None,
) -> Dict[str, Any]:
    """
    统一验证码/链接提取入口。

    返回字段与 extract_verification_info_with_options 兼容。
    """
    active_policy = policy or VerificationPolicy()
    source_text, match_source = build_source_text(email_input, code_source=active_policy.code_source)
    subject = email_input.subject
    content = extract_content_text_without_subject(email_input)
    html_raw = email_input.body_html or email_input.html_content

    verification_code, code_confidence = extract_verification_code_from_text(
        source_text,
        code_regex=active_policy.code_regex,
        code_length=active_policy.code_length,
    )

    links = extract_links(f"{subject} {content} {html_raw}".strip())
    prefer_keywords = active_policy.prefer_link_keywords or DEFAULT_LINK_KEYWORDS

    verification_link = None
    link_confidence = "low"
    should_pick_link = (not active_policy.enforce_mutual_exclusion) or (not verification_code)
    if should_pick_link:
        verification_link = pick_preferred_link(links, prefer_keywords)
        if verification_link:
            for keyword in prefer_keywords:
                if keyword and keyword.lower() in verification_link.lower():
                    link_confidence = "high"
                    break
            if link_confidence != "high":
                full_text_lower = f"{subject} {content}".lower()
                for phrase in LINK_CONTEXT_PHRASES:
                    if phrase.lower() in full_text_lower:
                        link_confidence = "high"
                        break

    confidence = "high" if code_confidence == "high" or link_confidence == "high" else "low"

    parts: List[str] = []
    if verification_code:
        parts.append(verification_code)
    if verification_link:
        parts.append(verification_link)
    formatted = " ".join(parts) if parts else None

    result = {
        "verification_code": verification_code,
        "verification_link": verification_link,
        "links": links,
        "formatted": formatted,
        "match_source": match_source,
        "confidence": confidence,
        "code_confidence": code_confidence,
        "link_confidence": link_confidence,
    }

    if active_policy.apply_confidence_gate:
        result = apply_confidence_gate(result, enforce_mutual_exclusion=active_policy.enforce_mutual_exclusion)

    expected_field = str(active_policy.expected_field or "").strip().lower()
    if expected_field == "code":
        result["verification_link"] = None
        result["link_confidence"] = "low"
        result["formatted"] = result.get("verification_code") or None
    elif expected_field == "link":
        result["verification_code"] = None
        result["code_confidence"] = "low"
        result["formatted"] = result.get("verification_link") or None

    return result


def apply_confidence_gate(extracted: Dict[str, Any], *, enforce_mutual_exclusion: bool = True) -> Dict[str, Any]:
    result = dict(extracted)

    if result.get("code_confidence") != "high":
        result["verification_code"] = None
    if result.get("link_confidence") != "high":
        result["verification_link"] = None

    if enforce_mutual_exclusion and result.get("verification_code"):
        result["verification_link"] = None
        result["link_confidence"] = "low"

    parts = [value for value in (result.get("verification_code"), result.get("verification_link")) if value]
    result["formatted"] = " ".join(parts) if parts else None
    result["confidence"] = (
        "high" if result.get("code_confidence") == "high" or result.get("link_confidence") == "high" else "low"
    )
    return result


def policy_from_resolved(
    resolved: Dict[str, Any] | None,
    *,
    code_source: str = "all",
    enforce_mutual_exclusion: bool = True,
    apply_confidence_gate: bool = False,
    expected_field: str | None = None,
) -> VerificationPolicy:
    payload = resolved or {}
    return VerificationPolicy(
        code_regex=payload.get("code_regex"),
        code_length=payload.get("code_length"),
        code_source=code_source,
        enforce_mutual_exclusion=enforce_mutual_exclusion,
        apply_confidence_gate=apply_confidence_gate,
        expected_field=expected_field,
    )


def extract_verification_from_email_dict(
    email: Dict[str, Any],
    *,
    code_regex: str | None = None,
    code_length: str | None = None,
    code_source: str = "all",
    prefer_link_keywords: list[str] | None = None,
    enforce_mutual_exclusion: bool = True,
    apply_confidence_gate_after: bool = False,
) -> Dict[str, Any]:
    """兼容旧 extract_verification_info_with_options 签名的薄封装。"""
    policy = VerificationPolicy(
        code_regex=code_regex,
        code_length=code_length,
        code_source=code_source,
        prefer_link_keywords=list(prefer_link_keywords or DEFAULT_LINK_KEYWORDS),
        enforce_mutual_exclusion=enforce_mutual_exclusion,
        apply_confidence_gate=apply_confidence_gate_after,
    )
    return extract_verification(VerificationInput.from_email_dict(email), policy)
