"""
CloudflareTempMailProvider
~~~~~~~~~~~~~~~~~~~~~~~~~~

对接 dreamhunter2333/cloudflare_temp_email 的 TempMailProviderBase 实现。

认证模型
--------
- 管理操作（创建/删除邮箱）：HTTP 头 ``x-admin-auth: <ADMIN_PASSWORD>``
- 用户操作（读取/删除邮件）：HTTP 头 ``Authorization: Bearer <jwt>``
  JWT 在创建邮箱时由 CF Worker 颁发，存储在 mailbox.meta["provider_jwt"]。

字段映射
--------
CF Worker 使用以下非标准字段名，本模块统一转换为平台标准字段名：
- ``source``      -> ``from_address``
- ``created_at``  -> ``timestamp`` (ISO 8601 -> int unix timestamp)
- ``id``          -> ``message_id`` (加 "cf_" 前缀，避免与其他 provider 冲突)
- ``raw``         -> 解析 MIME 后提取 subject/content/html_content/has_html
"""

from __future__ import annotations

import email as _email_lib
import email.policy
import json
import logging
import secrets
import string
import threading
import time
from contextlib import contextmanager
from datetime import datetime, timezone
from email.utils import getaddresses, parseaddr
from typing import Any, Collection, Iterator

import requests
from requests.adapters import HTTPAdapter

from outlook_web.repositories import settings as settings_repo
from outlook_web.services.temp_mail_provider_base import TempMailProviderBase, TempMailProviderReadError, register_provider

logger = logging.getLogger(__name__)

_CF_REQUEST_TIMEOUT = (7, 12)
_CF_SEND_WITH_ATTACHMENTS_TIMEOUT = (10, 45)
_CF_SETTINGS_REFRESH_TIMEOUT = (3, 5)
# 增量刷新：Worker 端逐封解析 MIME，单次取 100 封易触发 CPU 超限（503），改为小页逐页拉取
_CF_LIST_PAGE_SIZE = 20
_CF_LIST_MAX_MESSAGES = 100
_SEND_MAIL_DOMAINS_CACHE_TTL_SECONDS = 240.0
_SEND_MAIL_DOMAINS_ERROR_BACKOFF_SECONDS = 60.0
_SEND_MAIL_DOMAINS_WRITE_LOCK = threading.Lock()
_SEND_MAIL_DOMAINS_REFRESH_LOCK = threading.Lock()
_SEND_MAIL_DOMAINS_REFRESH_COND = threading.Condition(_SEND_MAIL_DOMAINS_REFRESH_LOCK)
_SEND_MAIL_DOMAINS_NEXT_REFRESH_AT: dict[str, float] = {}
_SEND_MAIL_DOMAINS_IN_FLIGHT: set[str] = set()
_SEND_MAIL_DOMAINS_GENERATION = 0
_CF_SESSION = requests.Session()
_CF_SESSION.trust_env = False
_CF_SESSION.headers.update({"Connection": "keep-alive"})
_CF_ADAPTER = HTTPAdapter(pool_connections=4, pool_maxsize=16, max_retries=0, pool_block=False)
_CF_SESSION.mount("http://", _CF_ADAPTER)
_CF_SESSION.mount("https://", _CF_ADAPTER)

DEFAULT_PREFIX_RULES = {
    "min_length": 1,
    "max_length": 32,
    "pattern": r"^[a-z0-9][a-z0-9._-]*$",
}


# ---------------------------------------------------------------------------
# 异常
# ---------------------------------------------------------------------------


class CloudflareTempMailProviderError(TempMailProviderReadError):
    def __init__(self, code: str, message: str, *, data: dict[str, Any] | None = None):
        super().__init__(code, message, data=data)


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------


def _map_cf_http_error(status_code: int, text: str = "") -> str:
    if status_code in (401, 403):
        return "UNAUTHORIZED"
    if status_code == 404:
        return "TEMP_EMAIL_NOT_FOUND"
    if status_code == 429:
        return "UPSTREAM_RATE_LIMITED"
    if status_code >= 500:
        return "UPSTREAM_SERVER_ERROR"
    return "UPSTREAM_BAD_PAYLOAD"


def _iso_to_timestamp(iso_str: str) -> int:
    """将 CF Worker 返回的 ISO 8601 字符串转换为 Unix timestamp（整数）。"""
    try:
        clean = iso_str.replace("Z", "+00:00")
        # 兼容毫秒格式：2025-12-07T10:30:00.000+00:00
        if "." in clean:
            clean = clean[: clean.index(".")] + clean[clean.index("+") :]
        parsed = datetime.fromisoformat(clean)
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return int(parsed.timestamp())
    except (ValueError, AttributeError):
        return 0


def _safe_int(value: Any, default: int = 0) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _decode_mime_header(raw_value: Any) -> str:
    text = str(raw_value or "")
    if not text:
        return ""
    try:
        from email.header import decode_header as _decode_header

        parts = []
        for part, charset in _decode_header(text):
            if isinstance(part, bytes):
                parts.append(part.decode(charset or "utf-8", errors="replace"))
            else:
                parts.append(str(part))
        decoded = "".join(parts)
    except Exception:
        decoded = text
    return " ".join(decoded.replace("\r", " ").replace("\n", " ").replace("\t", " ").split()).strip()


def _parse_mime_mailbox(raw_header: Any) -> tuple[str, str]:
    """先按 RFC 5322 解析地址头再仅解码显示名，避免 RFC 2047 伪装尖括号劫持回复收件人。"""
    text = str(raw_header or "").strip()
    if not text:
        return "", ""
    try:
        candidates = getaddresses([text])
    except Exception:
        candidates = [parseaddr(text)]
    for raw_name, raw_addr in candidates:
        addr = " ".join(str(raw_addr or "").replace("\r", " ").replace("\n", " ").split()).strip()
        if addr and "@" in addr:
            display_name = _decode_mime_header(raw_name)
            return display_name, addr
    return "", ""


def _parse_mime_raw(raw_mime: str) -> dict[str, Any]:
    """
    使用 Python 标准库解析 CF Worker 返回的原始 MIME 字符串。

    返回包含以下键的字典：
    - subject       : str
    - from_address  : str
    - from_name     : str
    - content       : str  （纯文本正文）
    - html_content  : str  （HTML 正文，可能为空）
    - has_html      : bool
    - reply_to      : str  （Reply-To 原始规范地址，可能为空）
    - reply_to_email: str  （RFC 解析后的纯回复邮箱地址，可能为空）
    - reply_to_name : str  （仅解码显示名后的回复收件人名称，可能为空）
    - rfc_message_id: str  （Message-ID 头，可能为空）
    - references    : str  （References 头，可能为空）
    """
    try:
        msg = _email_lib.message_from_string(raw_mime, policy=_email_lib.policy.compat32)
    except Exception:
        return {
            "subject": "",
            "from_address": "",
            "from_name": "",
            "content": raw_mime,
            "html_content": "",
            "has_html": False,
            "reply_to": "",
            "reply_to_email": "",
            "reply_to_name": "",
            "rfc_message_id": "",
            "references": "",
        }

    # subject
    subject = _decode_mime_header(msg.get("Subject", "") or "")

    # from_address / reply metadata：先解析真实邮箱，再仅解码显示名
    raw_from_header = str(msg.get("From", "") or "").strip()
    from_name, from_email = _parse_mime_mailbox(raw_from_header)
    from_address = from_email or raw_from_header
    raw_reply_to_header = str(msg.get("Reply-To", "") or "").strip()
    reply_to_name, reply_to_email = _parse_mime_mailbox(raw_reply_to_header)
    reply_to = reply_to_email
    rfc_message_id = " ".join(str(msg.get("Message-ID", "") or msg.get("Message-Id", "") or "").split()).strip()
    references = " ".join(str(msg.get("References", "") or "").split()).strip()

    # body parts
    plain_parts: list[str] = []
    html_parts: list[str] = []

    if msg.is_multipart():
        for part in msg.walk():
            ct = part.get_content_type()
            cdisp = str(part.get("Content-Disposition") or "")
            if "attachment" in cdisp:
                continue
            charset = part.get_content_charset() or "utf-8"
            try:
                payload = part.get_payload(decode=True)
                if payload is None:
                    continue
                text = payload.decode(charset, errors="replace")
            except Exception:
                continue
            if ct == "text/plain":
                plain_parts.append(text)
            elif ct == "text/html":
                html_parts.append(text)
    else:
        ct = msg.get_content_type()
        charset = msg.get_content_charset() or "utf-8"
        try:
            payload = msg.get_payload(decode=True)
            text = payload.decode(charset, errors="replace") if payload else ""
        except Exception:
            text = str(msg.get_payload() or "")
        if ct == "text/html":
            html_parts.append(text)
        else:
            plain_parts.append(text)

    content = "\n".join(plain_parts).strip()
    html_content = "\n".join(html_parts).strip()
    has_html = bool(html_content)

    return {
        "subject": subject,
        "from_address": from_address,
        "from_name": from_name,
        "content": content,
        "html_content": html_content,
        "has_html": has_html,
        "reply_to": reply_to,
        "reply_to_email": reply_to_email,
        "reply_to_name": reply_to_name,
        "rfc_message_id": rfc_message_id,
        "references": references,
    }


def _normalize_send_mail_domains(raw_domains: Any) -> list[str]:
    if not isinstance(raw_domains, list):
        return []
    domains: list[str] = []
    seen: set[str] = set()
    for item in raw_domains:
        name = str(item or "").strip().casefold()
        if not name or name in seen:
            continue
        seen.add(name)
        domains.append(name)
    return domains


@contextmanager
def cf_send_mail_domains_write_guard() -> Iterator[None]:
    """协调 cf_worker_base_url / cf_worker_send_mail_domains 的写库与代际更新，绝不在持锁时做网络 I/O。"""
    with _SEND_MAIL_DOMAINS_WRITE_LOCK:
        yield


def get_cf_send_mail_domains_generation() -> int:
    with _SEND_MAIL_DOMAINS_REFRESH_LOCK:
        return _SEND_MAIL_DOMAINS_GENERATION


def invalidate_cf_send_mail_domains_cache(base_url: str | None = None) -> None:
    """递增配置/同步代际号并失效 TTL，确保此前进行中的后台刷新结果不会回写覆盖。"""
    global _SEND_MAIL_DOMAINS_GENERATION
    normalized = str(base_url or "").strip().rstrip("/")
    with _SEND_MAIL_DOMAINS_REFRESH_LOCK:
        _SEND_MAIL_DOMAINS_GENERATION += 1
        if normalized:
            _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.pop(normalized, None)
        else:
            _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.clear()


def mark_cf_send_mail_domains_refreshed(
    base_url: str,
    *,
    ttl: float = _SEND_MAIL_DOMAINS_CACHE_TTL_SECONDS,
) -> None:
    global _SEND_MAIL_DOMAINS_GENERATION
    normalized = str(base_url or "").strip().rstrip("/")
    if not normalized:
        return
    with _SEND_MAIL_DOMAINS_REFRESH_LOCK:
        _SEND_MAIL_DOMAINS_GENERATION += 1
        _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT[normalized] = time.monotonic() + ttl


def _normalize_domain_entries(raw_domains: Any, default_domain: str) -> list[dict[str, Any]]:
    domains: list[dict[str, Any]] = []
    seen: set[str] = set()
    values: list[Any] = raw_domains if isinstance(raw_domains, list) else []
    for item in values:
        if isinstance(item, dict):
            name = str(item.get("name") or "").strip()
            enabled = bool(item.get("enabled", True))
        else:
            name = str(item or "").strip()
            enabled = True
        if not name or name in seen:
            continue
        seen.add(name)
        domains.append(
            {
                "name": name,
                "enabled": enabled,
                "is_default": bool(default_domain and name == default_domain),
            }
        )
    if default_domain and default_domain not in seen:
        domains.append({"name": default_domain, "enabled": True, "is_default": True})
    return domains


# ---------------------------------------------------------------------------
# Provider 实现
# ---------------------------------------------------------------------------


@register_provider
class CloudflareTempMailProvider(TempMailProviderBase):
    """
    对接 Cloudflare Workers Temp Email 的 Provider 实现。

    配置读取（来自 settings 表）：
    - ``cf_worker_base_url``          : CF Worker 部署地址（如 https://mail.example.workers.dev）
    - ``cf_worker_admin_key``         : CF Worker ADMIN_PASSWORDS 中的一个值
    - ``cf_worker_domains``           : CF Worker 配置的域名列表（JSON 数组）
    - ``cf_worker_default_domain``    : 默认域名
    - ``cf_worker_prefix_rules``      : 前缀规则（JSON 对象）
    """

    provider_name = "cloudflare_temp_mail"
    provider_label = "Cloudflare Worker"
    provider_version = "1.0.0"
    provider_author = "OutlookMail Plus"

    def __init__(self, *, provider_name: str | None = None):
        self.provider_name = provider_name or "cloudflare_temp_mail"

    # ------------------------------------------------------------------
    # 内部辅助
    # ------------------------------------------------------------------

    def _base_url(self) -> str:
        """读取 CF Worker 部署地址（cf_worker_base_url）。"""
        url = settings_repo.get_cf_worker_base_url().rstrip("/")
        return url

    def _admin_key(self) -> str:
        """读取 CF Worker 独立 Admin 密码（cf_worker_admin_key）。"""
        return settings_repo.get_cf_worker_admin_key()

    def _admin_headers(self) -> dict[str, str]:
        return {"x-admin-auth": self._admin_key(), "Content-Type": "application/json"}

    def _user_headers(self, jwt: str) -> dict[str, str]:
        return {"Authorization": f"Bearer {jwt}", "Content-Type": "application/json"}

    def _request(self, method: str, path: str, **kwargs: Any) -> requests.Response:
        normalized_method = str(method or "GET").upper()
        timeout = kwargs.pop("timeout", _CF_REQUEST_TIMEOUT)
        attempts = 2 if normalized_method in {"GET", "HEAD"} else 1
        last_error: requests.RequestException | None = None
        for attempt in range(attempts):
            try:
                response = _CF_SESSION.request(
                    normalized_method,
                    f"{self._base_url()}{path}",
                    timeout=timeout,
                    **kwargs,
                )
            except requests.Timeout:
                # Docker Desktop 到 Cloudflare 自定义域的首次 TLS 握手可能略超 5 秒。
                # 超时后立即重试只会放大等待时间，因此直接交给上层返回稳定错误。
                raise
            except requests.ConnectionError as exc:
                last_error = exc
                if attempt + 1 >= attempts:
                    raise
            else:
                if response.status_code not in {502, 503, 504} or attempt + 1 >= attempts:
                    return response
                response.close()
            time.sleep(0.2 * (attempt + 1))
        if last_error is not None:
            raise last_error
        raise requests.RequestException("CF Worker request failed without response")

    def _read_request(self, method: str, path: str, *, operation: str, **kwargs: Any) -> requests.Response:
        try:
            return self._request(method, path, **kwargs)
        except requests.Timeout as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_TIMEOUT",
                f"CF Worker {operation}超时",
            ) from exc
        except requests.RequestException as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_SERVER_ERROR",
                f"CF Worker {operation}失败: {exc}",
            ) from exc

    def _coerce_email(self, mailbox: dict[str, Any] | str) -> str:
        if isinstance(mailbox, dict):
            return str(mailbox.get("email") or "").strip()
        return str(mailbox or "").strip()

    def _get_jwt(self, mailbox: dict[str, Any] | str) -> str:
        """从 mailbox.meta 中取出 provider_jwt；无则返回空串。"""
        if isinstance(mailbox, dict):
            meta = mailbox.get("meta") or {}
            if isinstance(meta, str):
                try:
                    meta = json.loads(meta)
                except Exception:
                    meta = {}
            return str(meta.get("provider_jwt") or "").strip()
        return ""

    def _get_address_id(self, mailbox: dict[str, Any] | str) -> str:
        if not isinstance(mailbox, dict):
            return ""
        meta = mailbox.get("meta") or {}
        if isinstance(meta, str):
            try:
                meta = json.loads(meta)
            except Exception:
                meta = {}
        return str(meta.get("provider_mailbox_id") or "").strip()

    def is_send_mail_domains_refresh_due(self) -> bool:
        """判断是否已过缓存 TTL 且当前无进行中的刷新（纯内存短锁，不触发网络 I/O）。"""
        base_url = self._base_url()
        if not base_url:
            return False
        now = time.monotonic()
        with _SEND_MAIL_DOMAINS_REFRESH_LOCK:
            if base_url in _SEND_MAIL_DOMAINS_IN_FLIGHT:
                return False
            return now >= _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.get(base_url, 0.0)

    def refresh_send_mail_domains(
        self,
        *,
        force: bool = False,
        wait_in_flight: bool = False,
        wait_timeout: float | None = None,
    ) -> list[str]:
        """按短 TTL 从 CF Worker /open_api/settings 静默刷新已启用发信域名，失败时降级返回本地配置。"""
        base_url = self._base_url()
        if not base_url:
            return settings_repo.get_cf_worker_send_mail_domains()

        effective_wait_timeout = (
            float(_CF_SETTINGS_REFRESH_TIMEOUT[0] + _CF_SETTINGS_REFRESH_TIMEOUT[1])
            if wait_timeout is None
            else max(0.0, float(wait_timeout))
        )
        should_refresh = False
        start_generation = 0
        with _SEND_MAIL_DOMAINS_REFRESH_COND:
            if force:
                while base_url in _SEND_MAIL_DOMAINS_IN_FLIGHT:
                    _SEND_MAIL_DOMAINS_REFRESH_COND.wait()
                should_refresh = True
            else:
                if wait_in_flight and base_url in _SEND_MAIL_DOMAINS_IN_FLIGHT:
                    deadline = time.monotonic() + effective_wait_timeout
                    while base_url in _SEND_MAIL_DOMAINS_IN_FLIGHT:
                        remaining = deadline - time.monotonic()
                        if remaining <= 0:
                            break
                        _SEND_MAIL_DOMAINS_REFRESH_COND.wait(timeout=remaining)
                now = time.monotonic()
                if base_url not in _SEND_MAIL_DOMAINS_IN_FLIGHT and now >= _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.get(
                    base_url, 0.0
                ):
                    should_refresh = True
            if should_refresh:
                _SEND_MAIL_DOMAINS_IN_FLIGHT.add(base_url)
                start_generation = _SEND_MAIL_DOMAINS_GENERATION

        if not should_refresh:
            return settings_repo.get_cf_worker_send_mail_domains()

        refresh_succeeded = False
        stale = False
        refreshed_domains: list[str] | None = None
        try:
            result = self.get_cf_worker_domains(timeout=_CF_SETTINGS_REFRESH_TIMEOUT)
            if result.get("success"):
                raw_send_mail_domains = result.get("send_mail_domains")
                # 旧版 Worker 省略 sendMailDomains 时清空本地列表，确保能正确回退至 cf_worker_default_domain
                normalized_domains = (
                    _normalize_send_mail_domains(raw_send_mail_domains) if isinstance(raw_send_mail_domains, list) else []
                )
                with _SEND_MAIL_DOMAINS_WRITE_LOCK:
                    with _SEND_MAIL_DOMAINS_REFRESH_LOCK:
                        generation_current = _SEND_MAIL_DOMAINS_GENERATION == start_generation
                    current_base_url = self._base_url()
                    if not generation_current or current_base_url != base_url:
                        stale = True
                    else:
                        persisted = settings_repo.set_setting(
                            "cf_worker_send_mail_domains",
                            json.dumps(normalized_domains, ensure_ascii=False),
                            commit=True,
                        )
                        if persisted:
                            refreshed_domains = normalized_domains
                            refresh_succeeded = True
                        else:
                            logger.warning("[cf_provider] failed to persist cf_worker_send_mail_domains")
        except Exception as exc:
            logger.debug("[cf_provider] silent send_mail_domains refresh failed err=%s", exc)
        finally:
            with _SEND_MAIL_DOMAINS_REFRESH_COND:
                if _SEND_MAIL_DOMAINS_GENERATION == start_generation and not stale:
                    delay = (
                        _SEND_MAIL_DOMAINS_CACHE_TTL_SECONDS if refresh_succeeded else _SEND_MAIL_DOMAINS_ERROR_BACKOFF_SECONDS
                    )
                    next_at = time.monotonic() + delay
                    if refresh_succeeded:
                        _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT[base_url] = next_at
                    else:
                        _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT[base_url] = max(
                            _SEND_MAIL_DOMAINS_NEXT_REFRESH_AT.get(base_url, 0.0),
                            next_at,
                        )
                _SEND_MAIL_DOMAINS_IN_FLIGHT.discard(base_url)
                _SEND_MAIL_DOMAINS_REFRESH_COND.notify_all()

        if refreshed_domains is not None:
            return refreshed_domains
        return settings_repo.get_cf_worker_send_mail_domains()

    def get_capabilities(self, mailbox: dict[str, Any] | None = None) -> dict[str, bool]:
        email_addr = self._coerce_email(mailbox or {})
        domain = email_addr.rsplit("@", 1)[1].casefold() if "@" in email_addr else ""
        can_send = False
        if domain:
            send_mail_domains = _normalize_send_mail_domains(settings_repo.get_cf_worker_send_mail_domains())
            if send_mail_domains:
                can_send = domain in send_mail_domains
            else:
                default_domain = str(settings_repo.get_cf_worker_default_domain() or "").strip().casefold()
                can_send = bool(default_domain and domain == default_domain)
        return {
            "send_message": can_send,
            "list_sent_messages": True,
            "delete_sent_message": True,
            "clear_sent_messages": True,
        }

    def _build_meta(self, *, jwt: str = "", address_id: str = "") -> dict[str, Any]:
        return {
            "provider_name": self.provider_name,
            "provider_mailbox_id": address_id,
            "provider_jwt": jwt,
            "provider_cursor": "",
            "provider_labels": [],
            "provider_capabilities": {
                "delete_mailbox": True,
                "delete_message": True,
                "clear_messages": True,
                "send_message": True,
                "list_sent_messages": True,
                "delete_sent_message": True,
                "clear_sent_messages": True,
            },
            "provider_debug": {"bridge": "cloudflare_worker"},
        }

    def discover_mailbox(self, email_addr: str) -> dict[str, Any] | None:
        """按完整邮箱精确发现远程地址，不创建新邮箱。"""
        normalized_email = str(email_addr or "").strip()
        if not normalized_email or "@" not in normalized_email:
            return None
        if not self._base_url() or not self._admin_key():
            raise CloudflareTempMailProviderError(
                "TEMP_MAIL_PROVIDER_NOT_CONFIGURED",
                "CF Worker 地址或 Admin Key 未配置",
            )

        try:
            resp = self._request(
                "GET",
                "/admin/address/resolve",
                headers=self._admin_headers(),
                params={"email": normalized_email},
            )
        except requests.Timeout as exc:
            raise CloudflareTempMailProviderError("UPSTREAM_TIMEOUT", "CF Worker 地址查询超时") from exc
        except requests.RequestException as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_SERVER_ERROR",
                f"CF Worker 地址查询失败: {exc}",
            ) from exc

        if resp.status_code == 404:
            return self._discover_mailbox_legacy(normalized_email)
        if not resp.ok:
            self._raise_http_error(resp, operation="地址查询")

        try:
            data = resp.json()
        except Exception as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 地址查询返回非 JSON 响应",
            ) from exc
        return self._normalize_discovered_mailbox(data, normalized_email)

    def _discover_mailbox_legacy(self, email_addr: str) -> dict[str, Any] | None:
        resp = self._read_request(
            "GET",
            "/admin/address",
            operation="地址查询",
            headers=self._admin_headers(),
            params={"query": email_addr, "limit": 100, "offset": 0},
        )
        if not resp.ok:
            self._raise_http_error(resp, operation="地址查询")
        try:
            rows = (resp.json() or {}).get("results") or []
        except Exception as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 地址列表返回非 JSON 响应",
            ) from exc
        row = next(
            (item for item in rows if str(item.get("name") or "").strip().casefold() == email_addr.casefold()),
            None,
        )
        if not row:
            return None
        address_id = str(row.get("id") or "").strip()
        token_resp = self._read_request(
            "GET",
            f"/admin/show_password/{address_id}",
            operation="地址凭据查询",
            headers=self._admin_headers(),
        )
        if not token_resp.ok:
            self._raise_http_error(token_resp, operation="地址凭据查询")
        try:
            token_data = token_resp.json() or {}
        except Exception as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 地址凭据返回非 JSON 响应",
            ) from exc
        return self._normalize_discovered_mailbox({**row, "jwt": token_data.get("jwt")}, email_addr)

    def _normalize_discovered_mailbox(self, data: dict[str, Any], requested_email: str) -> dict[str, Any] | None:
        address = str(data.get("name") or data.get("address") or "").strip()
        if not address or address.casefold() != requested_email.casefold():
            return None
        address_id = str(data.get("id") or data.get("address_id") or "").strip()
        jwt = str(data.get("jwt") or "").strip()
        if not address_id or not jwt:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 地址查询缺少 id 或 jwt",
                data={"email": requested_email},
            )
        return {
            "success": True,
            "email": address,
            "provider_name": self.provider_name,
            "meta": self._build_meta(jwt=jwt, address_id=address_id),
        }

    def list_remote_mailboxes(self, *, after_id: int = 0, limit: int = 200) -> dict[str, Any]:
        """增量读取远程地址元数据，供本地后台同步。"""
        if not self._base_url() or not self._admin_key():
            return {"results": [], "next_cursor": int(after_id or 0), "supported": False}
        safe_after_id = max(0, int(after_id or 0))
        safe_limit = max(1, min(int(limit or 200), 500))
        try:
            resp = self._request(
                "GET",
                "/admin/address/sync",
                headers=self._admin_headers(),
                params={"after_id": safe_after_id, "limit": safe_limit},
            )
        except requests.Timeout as exc:
            raise CloudflareTempMailProviderError("UPSTREAM_TIMEOUT", "CF Worker 地址同步超时") from exc
        except requests.RequestException as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_SERVER_ERROR",
                f"CF Worker 地址同步失败: {exc}",
            ) from exc

        if resp.status_code == 404:
            return self._list_remote_mailboxes_legacy(after_id=safe_after_id, limit=safe_limit)
        if not resp.ok:
            self._raise_http_error(resp, operation="地址同步")
        try:
            data = resp.json() or {}
        except Exception as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 地址同步返回非 JSON 响应",
            ) from exc
        rows = data.get("results") or []
        if not isinstance(rows, list):
            raise CloudflareTempMailProviderError("UPSTREAM_BAD_PAYLOAD", "CF Worker 地址同步字段格式错误")
        next_cursor = max([safe_after_id] + [_safe_int(item.get("id")) for item in rows if isinstance(item, dict)])
        return {"results": rows, "next_cursor": next_cursor, "supported": True}

    def _list_remote_mailboxes_legacy(self, *, after_id: int, limit: int) -> dict[str, Any]:
        offset = 0
        collected: list[dict[str, Any]] = []
        while len(collected) < limit:
            resp = self._read_request(
                "GET",
                "/admin/address",
                operation="地址同步",
                headers=self._admin_headers(),
                params={
                    "limit": min(100, limit - len(collected)),
                    "offset": offset,
                    "sort_by": "id",
                    "sort_order": "ascend",
                },
            )
            if not resp.ok:
                self._raise_http_error(resp, operation="地址同步")
            try:
                data = resp.json() or {}
            except Exception as exc:
                raise CloudflareTempMailProviderError(
                    "UPSTREAM_BAD_PAYLOAD",
                    "CF Worker 地址同步返回非 JSON 响应",
                ) from exc
            rows = data.get("results") or []
            if not isinstance(rows, list):
                raise CloudflareTempMailProviderError(
                    "UPSTREAM_BAD_PAYLOAD",
                    "CF Worker 地址同步字段格式错误",
                )
            if not rows:
                break
            collected.extend(item for item in rows if isinstance(item, dict) and _safe_int(item.get("id")) > after_id)
            offset += len(rows)
            if offset >= _safe_int(data.get("count")):
                break
        rows = collected[:limit]
        next_cursor = max([after_id] + [_safe_int(item.get("id")) for item in rows])
        return {"results": rows, "next_cursor": next_cursor, "supported": False}

    def save_cleanup_protected_addresses(self, addresses: list[str]) -> bool:
        """整表覆盖 Worker 清理保护名单；未配置 Worker 时返回 False。"""
        if not self._base_url() or not self._admin_key():
            return False
        resp = self._read_request(
            "POST",
            "/admin/cleanup_protected_addresses",
            operation="清理保护名单同步",
            headers=self._admin_headers(),
            json={"addresses": addresses},
        )
        if not resp.ok:
            self._raise_http_error(resp, operation="清理保护名单同步")
        return True

    def _raise_http_error(self, resp: requests.Response, *, operation: str) -> None:
        code = _map_cf_http_error(resp.status_code, resp.text)
        raise CloudflareTempMailProviderError(
            code,
            f"CF Worker {operation} 失败 HTTP {resp.status_code}",
            data={"status_code": resp.status_code, "body": resp.text[:500]},
        )

    # ------------------------------------------------------------------
    # TempMailProviderBase 接口实现
    # ------------------------------------------------------------------

    def get_options(self) -> dict[str, Any]:
        cf_domains = settings_repo.get_cf_worker_domains()
        cf_default_domain = settings_repo.get_cf_worker_default_domain()
        cf_prefix_rules = settings_repo.get_cf_worker_prefix_rules()

        # 当 cf_worker_domains 为空且 base_url 已配置时，自动调用
        # GET {base_url}/open_api/settings 拉取 domains，并写回 cf_worker_domains /
        # cf_worker_default_domain。同步失败保持非阻塞。
        if not cf_domains:
            base_url = self._base_url()
            if base_url:
                try:
                    start_generation = get_cf_send_mail_domains_generation()
                    sync_result = self.get_cf_worker_domains()
                    if sync_result.get("success") and (sync_result.get("domains") or []):
                        domains: list[str] = sync_result.get("domains") or []
                        default_domain: str = str(sync_result.get("default_domain") or "").strip()
                        domains_payload = [{"name": d, "enabled": True} for d in domains if str(d or "").strip()]
                        if domains_payload:
                            synced_send_mail_domains = sync_result.get("send_mail_domains")
                            normalized_send_mail_domains = (
                                _normalize_send_mail_domains(synced_send_mail_domains)
                                if isinstance(synced_send_mail_domains, list)
                                else []
                            )
                            with _SEND_MAIL_DOMAINS_WRITE_LOCK:
                                if get_cf_send_mail_domains_generation() == start_generation and self._base_url() == base_url:
                                    settings_repo.set_setting(
                                        "cf_worker_domains",
                                        json.dumps(domains_payload, ensure_ascii=False),
                                        commit=True,
                                    )
                                    if default_domain:
                                        settings_repo.set_setting(
                                            "cf_worker_default_domain",
                                            default_domain,
                                            commit=True,
                                        )
                                    persisted_send_mail = settings_repo.set_setting(
                                        "cf_worker_send_mail_domains",
                                        json.dumps(normalized_send_mail_domains, ensure_ascii=False),
                                        commit=True,
                                    )
                                    if persisted_send_mail:
                                        mark_cf_send_mail_domains_refreshed(base_url)
                            # 重新读取一次，确保后续逻辑使用最新配置（并避免重复回源）
                            cf_domains = settings_repo.get_cf_worker_domains()
                            cf_default_domain = settings_repo.get_cf_worker_default_domain()
                except Exception as exc:
                    logger.warning("[cf_provider] auto sync domains failed err=%s", exc)

        domains_payload = cf_domains
        default_domain = (cf_default_domain or "").strip()
        prefix_rules = cf_prefix_rules

        # 防御：确保类型
        if not isinstance(domains_payload, list):
            domains_payload = []
        if not isinstance(prefix_rules, dict):
            prefix_rules = {}

        normalized_prefix_rules = {
            "min_length": int(prefix_rules.get("min_length", DEFAULT_PREFIX_RULES["min_length"])),
            "max_length": int(prefix_rules.get("max_length", DEFAULT_PREFIX_RULES["max_length"])),
            "pattern": str(prefix_rules.get("pattern") or DEFAULT_PREFIX_RULES["pattern"]),
        }

        normalized_domains = _normalize_domain_entries(domains_payload, default_domain)
        base_url = self._base_url()
        configured = bool(base_url and self._admin_key() and any(item.get("enabled") for item in normalized_domains))

        return {
            "domain_strategy": "auto_or_manual",
            "default_mode": "auto",
            "domains": normalized_domains,
            "prefix_rules": normalized_prefix_rules,
            "provider": self.provider_name,
            "provider_name": self.provider_name,
            "provider_label": "cloudflare_temp_mail",
            "api_base_url": base_url,
            "configured": configured,
            "capabilities": self.get_capabilities(),
        }

    def create_mailbox(self, *, prefix: str | None = None, domain: str | None = None) -> dict[str, Any]:
        """
        调用 POST /admin/new_address 创建邮箱。

        返回格式：
        - 成功：{"success": True, "email": "...", "meta": {...}}
        - 失败：{"success": False, "error": "...", "error_code": "..."}
        """
        base_url = self._base_url()
        if not base_url:
            return {
                "success": False,
                "error": "CF Worker base_url 未配置",
                "error_code": "TEMP_MAIL_PROVIDER_NOT_CONFIGURED",
            }
        if not self._admin_key():
            return {
                "success": False,
                "error": "CF Worker admin key 未配置",
                "error_code": "TEMP_MAIL_PROVIDER_NOT_CONFIGURED",
            }

        # 确定目标域名
        options = self.get_options()
        domains_list: list[dict[str, Any]] = options.get("domains") or []
        enabled_domains = [d["name"] for d in domains_list if d.get("enabled")]
        target_domain = (domain or "").strip()
        if not target_domain:
            # 优先使用 is_default，其次第一个 enabled
            for d in domains_list:
                if d.get("is_default") and d.get("enabled"):
                    target_domain = d["name"]
                    break
            if not target_domain and enabled_domains:
                target_domain = enabled_domains[0]

        if not target_domain:
            return {
                "success": False,
                "error": "未配置可用域名",
                "error_code": "TEMP_MAIL_PROVIDER_NOT_CONFIGURED",
            }

        # CF Worker 要求 name 不能为空字符串（空串会返回 400 "Required field is missing"）。
        # 当调用方未指定 prefix 时，在 Python 侧生成随机 8 字符前缀。
        effective_name = (prefix or "").strip()
        if not effective_name:
            alphabet = string.ascii_lowercase + string.digits
            effective_name = "".join(secrets.choice(alphabet) for _ in range(8))

        # 验证：CF Worker v1.5.0+ 支持 domain 字段，可用于多域名创建。
        # 若 target_domain 非空，则传入 domain 字段以支持指定域名创建；
        # 若 target_domain 为空，则省略 domain 字段，让 CF Worker 使用其内置默认域名。
        payload: dict[str, Any] = {
            "name": effective_name,
            "enablePrefix": False,  # 禁止 CF 自动加前缀，避免邮箱名不符合预期
        }
        if target_domain:
            payload["domain"] = target_domain

        try:
            resp = self._request(
                "POST",
                "/admin/new_address",
                headers=self._admin_headers(),
                json=payload,
            )
        except requests.Timeout:
            return {
                "success": False,
                "error": "CF Worker 请求超时",
                "error_code": "UPSTREAM_TIMEOUT",
            }
        except requests.RequestException as exc:
            return {
                "success": False,
                "error": f"CF Worker 网络错误: {exc}",
                "error_code": "UPSTREAM_SERVER_ERROR",
            }

        if not resp.ok:
            code = _map_cf_http_error(resp.status_code, resp.text)
            return {
                "success": False,
                "error": f"CF Worker 创建邮箱失败 HTTP {resp.status_code}",
                "error_code": code,
            }

        try:
            data = resp.json()
        except Exception:
            return {
                "success": False,
                "error": "CF Worker 返回非 JSON 响应",
                "error_code": "UPSTREAM_BAD_PAYLOAD",
            }

        address = str(data.get("address") or "").strip()
        jwt = str(data.get("jwt") or "").strip()
        address_id = str(data.get("address_id") or data.get("id") or "").strip()

        if not address:
            return {
                "success": False,
                "error": "CF Worker 未返回邮箱地址",
                "error_code": "UPSTREAM_BAD_PAYLOAD",
            }

        return {
            "success": True,
            "email": address,
            "meta": self._build_meta(jwt=jwt, address_id=address_id),
        }

    def delete_mailbox(self, mailbox: dict[str, Any]) -> bool:
        """调用 DELETE /admin/delete_address/:id 删除邮箱（按数字 address_id）。

        CF Worker 正确路由为 DELETE /admin/delete_address/{id}，
        id 是创建邮箱时返回的数字 address_id，存储在 meta["provider_mailbox_id"] 中。
        """
        address_id = ""
        if isinstance(mailbox, dict):
            meta_raw = mailbox.get("meta") or {}
            if isinstance(meta_raw, str):
                try:
                    meta_raw = json.loads(meta_raw)
                except Exception:
                    meta_raw = {}
            address_id = str(meta_raw.get("provider_mailbox_id") or "").strip()

        if not address_id:
            email_addr = self._coerce_email(mailbox)
            logger.warning(
                "[cf_provider] delete_mailbox: no address_id in meta for %s, cannot delete",
                email_addr,
            )
            return False

        try:
            resp = self._request(
                "DELETE",
                f"/admin/delete_address/{address_id}",
                headers=self._admin_headers(),
            )
            return resp.ok
        except requests.RequestException as exc:
            logger.warning("[cf_provider] delete_mailbox failed id=%s err=%s", address_id, exc)
            return False

    def list_messages(
        self,
        mailbox: dict[str, Any] | str,
        *,
        known_message_ids: Collection[str] | None = None,
    ) -> list[dict[str, Any]]:
        """
        调用 GET /api/parsed_mails（旧 Worker 回退 /api/mails）获取邮件列表。

        注意：正确路由为 /api/mails（不是 /mails，后者返回 HTML 前端页面）。

        known_message_ids 为本地已保存的邮件 ID（cf_ 前缀）。传入时按小页增量拉取：
        Worker 按 id 倒序返回，某页最旧一封已在本地即说明更新的邮件均已取到，停止翻页。
        未传入时保持单次取 100 封。

        返回列表中每项的字段符合平台标准（供 save_temp_email_messages 使用）：
        - id, message_id, from_address, subject, content, html_content, has_html, timestamp
        """
        email_addr = self._coerce_email(mailbox)
        jwt = self._get_jwt(mailbox) if isinstance(mailbox, dict) else ""

        if not jwt:
            raise CloudflareTempMailProviderError(
                "UNAUTHORIZED",
                f"邮箱 {email_addr} 缺少 provider_jwt，无法读取邮件",
                data={"email": email_addr},
            )

        if known_message_ids is None:
            cf_mails, _ = self._fetch_message_page(email_addr, jwt, limit=_CF_LIST_MAX_MESSAGES, offset=0)
            return self._normalize_cf_messages(cf_mails)

        known = set(known_message_ids)
        fetched_ids: set[str] = set()
        collected: list[dict[str, Any]] = []
        offset = 0
        total = 0
        while offset < _CF_LIST_MAX_MESSAGES:
            cf_mails, count = self._fetch_message_page(email_addr, jwt, limit=_CF_LIST_PAGE_SIZE, offset=offset)
            if offset == 0:
                total = count
            collected.extend(cf_mails)
            fetched_ids.update(f"cf_{cf_msg.get('id')}" for cf_msg in cf_mails)
            offset += len(cf_mails)
            if len(cf_mails) < _CF_LIST_PAGE_SIZE or (total and offset >= total):
                break
            # 本地 ID 可能不连续（推送/详情单独入库、个别保存失败），总数在拉取范围内时
            # 需本地与已取邮件覆盖全部上游邮件才提前停止，否则继续翻页补齐缺口
            if f"cf_{cf_mails[-1].get('id')}" in known and (
                total > _CF_LIST_MAX_MESSAGES or len(known | fetched_ids) >= total
            ):
                break
        return self._normalize_cf_messages(collected)

    def _fetch_message_page(self, email_addr: str, jwt: str, *, limit: int, offset: int) -> tuple[list, int]:
        try:
            resp = self._request(
                "GET",
                "/api/parsed_mails",
                params={"limit": limit, "offset": offset},
                headers=self._user_headers(jwt),
            )
        except requests.Timeout:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_TIMEOUT",
                "CF Worker 读取邮件超时",
                data={"email": email_addr},
            )
        except requests.RequestException as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_SERVER_ERROR",
                f"CF Worker 网络错误: {exc}",
                data={"email": email_addr},
            )

        if resp.status_code == 404:
            try:
                resp = self._request(
                    "GET",
                    "/api/mails",
                    params={"limit": limit, "offset": offset},
                    headers=self._user_headers(jwt),
                )
            except requests.Timeout as exc:
                raise CloudflareTempMailProviderError(
                    "UPSTREAM_TIMEOUT",
                    "CF Worker 读取邮件超时",
                    data={"email": email_addr},
                ) from exc
            except requests.RequestException as exc:
                raise CloudflareTempMailProviderError(
                    "UPSTREAM_SERVER_ERROR",
                    f"CF Worker 网络错误: {exc}",
                    data={"email": email_addr},
                ) from exc

        if not resp.ok:
            code = _map_cf_http_error(resp.status_code, resp.text)
            raise CloudflareTempMailProviderError(
                code,
                f"CF Worker 读取邮件失败 HTTP {resp.status_code}",
                data={"email": email_addr, "status_code": resp.status_code},
            )

        try:
            data = resp.json()
        except Exception:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 邮件列表返回非 JSON 响应",
                data={"email": email_addr},
            )

        cf_mails = data.get("results") or data.get("mails") or []
        if not isinstance(cf_mails, list):
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 邮件列表字段格式错误",
                data={"email": email_addr},
            )
        return cf_mails, _safe_int(data.get("count"))

    def _normalize_cf_messages(self, cf_mails: list) -> list[dict[str, Any]]:
        results: list[dict[str, Any]] = []
        seen_ids: set[str] = set()
        for cf_msg in cf_mails:
            try:
                normalized = self._normalize_cf_message(cf_msg)
                # 翻页期间有新邮件到达会使偏移后移，按 ID 去重
                if normalized["id"] in seen_ids:
                    continue
                seen_ids.add(normalized["id"])
                results.append(normalized)
            except Exception as exc:
                logger.warning(
                    "[cf_provider] failed to parse cf_msg id=%s err=%s",
                    cf_msg.get("id"),
                    exc,
                )
        return results

    def _normalize_cf_message(self, cf_msg: dict[str, Any]) -> dict[str, Any]:
        """将 CF Worker 原始邮件结构转换为平台标准结构。"""
        cf_id = cf_msg.get("id")
        # BUG-CF-05：加 cf_ 前缀避免与其他 provider 的 ID 冲突
        message_id = f"cf_{cf_id}" if cf_id is not None else ""

        created_at_str = str(cf_msg.get("created_at") or "")
        # BUG-CF-07：ISO 字符串 -> int timestamp
        timestamp = _iso_to_timestamp(created_at_str) if created_at_str else 0

        raw_mime = str(cf_msg.get("raw") or "")
        if raw_mime:
            parsed = _parse_mime_raw(raw_mime)
        else:
            parsed = {
                "subject": "",
                "from_address": "",
                "content": "",
                "html_content": "",
                "has_html": False,
            }

        parsed_sender_raw = str(cf_msg.get("sender") or cf_msg.get("from_address") or "").strip()
        parsed_sender_name, parsed_sender_addr = _parse_mime_mailbox(parsed_sender_raw)
        explicit_from_email = str(cf_msg.get("from_email") or "").strip()
        explicit_from_name = str(cf_msg.get("from_name") or "").strip()
        parsed_sender = explicit_from_email or parsed_sender_addr or parsed_sender_raw
        parsed_content = str(cf_msg.get("text") or cf_msg.get("content") or "")
        parsed_html = str(cf_msg.get("html") or cf_msg.get("html_content") or "")

        # BUG-CF-01：优先使用 Worker 服务端解析字段，再回退本地 MIME 解析与 source。
        from_address = (parsed_sender or parsed.get("from_address") or str(cf_msg.get("source") or "")).strip()

        # subject 优先从 MIME 中取，其次从顶层字段取（部分 CF 版本可能有）
        subject = (str(cf_msg.get("subject") or "") or parsed.get("subject") or "").strip()

        # message_id 字段（RFC 822 Message-ID），用于去重及标准回复线索头
        cf_message_id_header = str(
            cf_msg.get("rfc_message_id") or cf_msg.get("message_id") or parsed.get("rfc_message_id") or ""
        ).strip()
        reply_to_email = str(cf_msg.get("reply_to_email") or "").strip()
        reply_to_name = str(cf_msg.get("reply_to_name") or "").strip()
        if not reply_to_email:
            raw_reply_to = str(cf_msg.get("reply_to") or "").strip()
            if raw_reply_to:
                reply_to_name, reply_to_email = _parse_mime_mailbox(raw_reply_to)
            elif parsed.get("reply_to_email"):
                reply_to_email = str(parsed.get("reply_to_email") or "").strip()
                reply_to_name = str(parsed.get("reply_to_name") or "").strip()
            elif explicit_from_email:
                reply_to_email = explicit_from_email
                reply_to_name = explicit_from_name
            elif parsed_sender_addr:
                reply_to_email = parsed_sender_addr
                reply_to_name = parsed_sender_name
            elif parsed.get("from_address") and "@" in str(parsed.get("from_address")):
                reply_to_email = str(parsed.get("from_address") or "").strip()
                reply_to_name = str(parsed.get("from_name") or "").strip()
        references = str(cf_msg.get("references") or parsed.get("references") or "").strip()
        header_from = (parsed_sender_raw or parsed.get("from_address") or "").strip()

        normalized: dict[str, Any] = {
            "id": message_id,  # 供 save_temp_email_messages 的 msg.get("id") 使用
            "message_id": message_id,  # 冗余，方便直接读取
            "from_address": from_address,
            "source": from_address,  # 保留原始字段（兼容 save_temp_email_messages 的 source fallback）
            "subject": subject,
            "content": parsed_content or parsed.get("content", ""),
            "html_content": parsed_html or parsed.get("html_content", ""),
            "has_html": bool(parsed_html or parsed.get("has_html", False)),
            "timestamp": timestamp,
            "created_at": created_at_str,
            "raw_message_id": cf_message_id_header,
        }
        if header_from:
            normalized["header_from"] = header_from
        if reply_to_email:
            normalized["reply_to_email"] = reply_to_email
            normalized["reply_to"] = reply_to_email
        if reply_to_name:
            normalized["reply_to_name"] = reply_to_name
        if cf_message_id_header:
            normalized["rfc_message_id"] = cf_message_id_header
        if references:
            normalized["references"] = references
        return normalized

    def get_message_detail(self, mailbox: dict[str, Any] | str, message_id: str) -> dict[str, Any] | None:
        """
        优先调用 GET /api/parsed_mail/:id，旧 Worker 再回退列表过滤。
        """
        jwt = self._get_jwt(mailbox) if isinstance(mailbox, dict) else ""
        if not jwt:
            raise CloudflareTempMailProviderError(
                "UNAUTHORIZED",
                f"邮箱 {self._coerce_email(mailbox)} 缺少 provider_jwt，无法读取邮件",
            )
        cf_id = message_id[3:] if message_id.startswith("cf_") else message_id
        try:
            resp = self._request(
                "GET",
                f"/api/parsed_mail/{cf_id}",
                headers=self._user_headers(jwt),
            )
        except requests.Timeout as exc:
            raise CloudflareTempMailProviderError("UPSTREAM_TIMEOUT", "CF Worker 读取邮件详情超时") from exc
        except requests.RequestException as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_SERVER_ERROR",
                f"CF Worker 读取邮件详情失败: {exc}",
            ) from exc

        if resp.status_code == 404:
            messages = self.list_messages(mailbox)
            return next(
                (msg for msg in messages if msg.get("id") == message_id or msg.get("message_id") == message_id),
                None,
            )
        if not resp.ok:
            self._raise_http_error(resp, operation="读取邮件详情")
        try:
            data = resp.json()
        except Exception as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 邮件详情返回非 JSON 响应",
            ) from exc
        if not data:
            return None
        return self._normalize_cf_message(data)

    def delete_message(self, mailbox: dict[str, Any] | str, message_id: str) -> bool:
        """
        调用 DELETE /api/mails/{id} 删除单封邮件。

        注意：正确路由为 /api/mails/{id}（不是 /mails/{id}，后者返回 405）。
        message_id 为平台格式 ``cf_<int>``，需还原为 CF 整数 ID。
        """
        jwt = self._get_jwt(mailbox) if isinstance(mailbox, dict) else ""
        if not jwt:
            logger.warning(
                "[cf_provider] delete_message: no jwt for %s",
                self._coerce_email(mailbox),
            )
            return False

        # 还原 CF 整数 ID
        cf_id: str = message_id
        if message_id.startswith("cf_"):
            cf_id = message_id[3:]

        try:
            resp = self._request(
                "DELETE",
                f"/api/mails/{cf_id}",
                headers=self._user_headers(jwt),
            )
            return resp.ok
        except requests.RequestException as exc:
            logger.warning("[cf_provider] delete_message failed id=%s err=%s", message_id, exc)
            return False

    def clear_messages(self, mailbox: dict[str, Any] | str) -> bool:
        """调用 DELETE /admin/clear_inbox/{addr_id} 清空邮箱所有邮件（Admin 接口）。

        注意：用户侧没有 clear_messages 路由，需用 Admin 接口 /admin/clear_inbox/{id}，
        id 为 meta["provider_mailbox_id"]（数字 address_id）。
        """
        address_id = ""
        if isinstance(mailbox, dict):
            meta_raw = mailbox.get("meta") or {}
            if isinstance(meta_raw, str):
                try:
                    meta_raw = json.loads(meta_raw)
                except Exception:
                    meta_raw = {}
            address_id = str(meta_raw.get("provider_mailbox_id") or "").strip()

        if not address_id:
            logger.warning(
                "[cf_provider] clear_messages: no address_id for %s",
                self._coerce_email(mailbox),
            )
            return False

        try:
            resp = self._request(
                "DELETE",
                f"/admin/clear_inbox/{address_id}",
                headers=self._admin_headers(),
            )
            return resp.ok
        except requests.RequestException as exc:
            logger.warning("[cf_provider] clear_messages failed err=%s", exc)
            return False

    def send_message(
        self,
        mailbox: dict[str, Any],
        *,
        to_email: str,
        subject: str,
        content: str,
        is_html: bool = False,
        from_name: str = "",
        to_name: str = "",
        attachments: list[dict[str, Any]] | None = None,
        in_reply_to: str = "",
        references: str = "",
    ) -> dict[str, Any]:
        email_addr = self._coerce_email(mailbox)
        if not self.get_capabilities(mailbox).get("send_message"):
            raise CloudflareTempMailProviderError(
                "TEMP_EMAIL_SEND_UNSUPPORTED",
                "当前临时邮箱域名未启用发信",
                data={"email": email_addr},
            )
        payload: dict[str, Any] = {
            "from_name": str(from_name or "").strip(),
            "from_mail": email_addr,
            "to_name": str(to_name or "").strip(),
            "to_mail": str(to_email or "").strip(),
            "subject": str(subject or "").strip(),
            "content": str(content or ""),
            "is_html": bool(is_html),
        }
        if str(in_reply_to or "").strip():
            payload["in_reply_to"] = str(in_reply_to).strip()
        if str(references or "").strip():
            payload["references"] = str(references).strip()
        request_kwargs: dict[str, Any] = {
            "headers": self._admin_headers(),
            "json": payload,
        }
        if attachments:
            payload["attachments"] = attachments
            request_kwargs["timeout"] = _CF_SEND_WITH_ATTACHMENTS_TIMEOUT
        resp = self._read_request(
            "POST",
            "/admin/send_mail",
            operation="发送邮件",
            **request_kwargs,
        )
        if not resp.ok:
            self._raise_http_error(resp, operation="发送邮件")
        try:
            data = resp.json() or {}
        except Exception as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 发信返回非 JSON 响应",
            ) from exc
        return {"success": True, "status": str(data.get("status") or "ok")}

    def list_sent_messages(
        self,
        mailbox: dict[str, Any],
        *,
        limit: int = 100,
        offset: int = 0,
    ) -> dict[str, Any]:
        email_addr = self._coerce_email(mailbox)
        resp = self._read_request(
            "GET",
            "/admin/sendbox",
            operation="读取发件箱",
            headers=self._admin_headers(),
            params={"address": email_addr, "limit": max(1, min(int(limit), 100)), "offset": max(0, int(offset))},
        )
        if not resp.ok:
            self._raise_http_error(resp, operation="读取发件箱")
        try:
            data = resp.json() or {}
        except Exception as exc:
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 发件箱返回非 JSON 响应",
            ) from exc
        rows = data.get("results") or []
        if not isinstance(rows, list):
            raise CloudflareTempMailProviderError(
                "UPSTREAM_BAD_PAYLOAD",
                "CF Worker 发件箱字段格式错误",
            )
        return {
            "items": [self._normalize_cf_sent_message(row) for row in rows if isinstance(row, dict)],
            "count": _safe_int(data.get("count"), len(rows)),
        }

    def _normalize_cf_sent_message(self, row: dict[str, Any]) -> dict[str, Any]:
        raw_value = row.get("raw")
        if isinstance(raw_value, dict):
            payload = dict(raw_value)
        else:
            try:
                parsed = json.loads(str(raw_value or "{}"))
                payload = parsed if isinstance(parsed, dict) else {}
            except Exception:
                payload = {}

        if str(payload.get("version") or "").lower() == "v2":
            to_email = str(payload.get("to_mail") or "").strip()
            to_name = str(payload.get("to_name") or "").strip()
            subject = str(payload.get("subject") or "")
            content = str(payload.get("content") or "")
            is_html = bool(payload.get("is_html"))
        else:
            recipients = payload.get("personalizations") or []
            recipient_values: list[str] = []
            for personalization in recipients if isinstance(recipients, list) else []:
                for recipient in (personalization or {}).get("to") or []:
                    if isinstance(recipient, dict) and recipient.get("email"):
                        recipient_values.append(str(recipient["email"]))
            content_rows = payload.get("content") or []
            first_content = content_rows[0] if isinstance(content_rows, list) and content_rows else {}
            to_email = ", ".join(recipient_values)
            to_name = ""
            subject = str(payload.get("subject") or "")
            content = str((first_content or {}).get("value") or "")
            is_html = str((first_content or {}).get("type") or "").lower() != "text/plain"

        raw_attachments = payload.get("attachments")
        attachments: list[dict[str, Any]] = []
        if isinstance(raw_attachments, list):
            for item in raw_attachments:
                if not isinstance(item, dict):
                    continue
                filename = str(item.get("filename") or "").strip()
                if not filename:
                    continue
                att_meta: dict[str, Any] = {"filename": filename}
                content_type = str(item.get("content_type") or "").strip()
                if content_type:
                    att_meta["content_type"] = content_type
                size = _safe_int(item.get("size"), 0)
                if size > 0:
                    att_meta["size"] = size
                attachments.append(att_meta)

        created_at = str(row.get("created_at") or "")
        raw_id = str(row.get("id") or "").strip()
        normalized: dict[str, Any] = {
            "id": f"cf_sent_{raw_id}" if raw_id else "",
            "from": str(row.get("address") or "").strip(),
            "to": f"{to_name} <{to_email}>" if to_name else to_email,
            "to_email": to_email,
            "to_name": to_name,
            "subject": subject,
            "content": content,
            "is_html": is_html,
            "body_type": "html" if is_html else "text",
            "created_at": created_at,
            "timestamp": _iso_to_timestamp(created_at) if created_at else 0,
        }
        if attachments:
            normalized["attachments"] = attachments
        return normalized

    def delete_sent_message(self, mailbox: dict[str, Any], message_id: str) -> bool:
        raw_id = str(message_id or "")
        if raw_id.startswith("cf_sent_"):
            raw_id = raw_id[len("cf_sent_") :]
        if not raw_id:
            return False
        try:
            resp = self._request(
                "DELETE",
                f"/admin/sendbox/{raw_id}",
                headers=self._admin_headers(),
                params={"address": self._coerce_email(mailbox)},
            )
            if not resp.ok:
                return False
            try:
                data = resp.json() or {}
            except Exception:
                return True
            return bool(data.get("success", True)) and data.get("deleted", True) is not False
        except requests.RequestException as exc:
            logger.warning("[cf_provider] delete_sent_message failed id=%s err=%s", message_id, exc)
            return False

    def clear_sent_messages(self, mailbox: dict[str, Any]) -> bool:
        address_id = self._get_address_id(mailbox)
        if not address_id:
            logger.warning("[cf_provider] clear_sent_messages: no address_id for %s", self._coerce_email(mailbox))
            return False
        try:
            resp = self._request(
                "DELETE",
                f"/admin/clear_sent_items/{address_id}",
                headers=self._admin_headers(),
            )
            return resp.ok
        except requests.RequestException as exc:
            logger.warning("[cf_provider] clear_sent_messages failed err=%s", exc)
            return False

    def get_cf_worker_domains(self, *, timeout: tuple[float, float] | None = None) -> dict[str, Any]:
        """
        查询 CF Worker 的 GET /open_api/settings 接口，
        获取 CF Worker 上配置的可用域名列表（无需鉴权，公开接口）。

        返回格式：
        - 成功：{"success": True, "domains": ["a.com", "b.com"], "default_domain": "a.com",
                  "send_mail_domains": ["a.com"], "title": "...", "version": "..."}
        - 失败：{"success": False, "error": "...", "error_code": "..."}

        用途：管理员可通过此接口将 CF Worker 的实际域名配置同步到本地 settings 表，
        避免手动维护 temp_mail_domains / temp_mail_default_domain。
        """
        base_url = self._base_url()
        if not base_url:
            return {
                "success": False,
                "error": "CF Worker base_url 未配置",
                "error_code": "TEMP_MAIL_PROVIDER_NOT_CONFIGURED",
            }

        try:
            if timeout is not None:
                resp = self._request("GET", "/open_api/settings", timeout=timeout)
            else:
                resp = self._request("GET", "/open_api/settings")
        except requests.Timeout:
            return {
                "success": False,
                "error": "CF Worker 请求超时",
                "error_code": "UPSTREAM_TIMEOUT",
            }
        except requests.RequestException as exc:
            return {
                "success": False,
                "error": f"CF Worker 网络错误: {exc}",
                "error_code": "UPSTREAM_SERVER_ERROR",
            }

        if not resp.ok:
            return {
                "success": False,
                "error": f"CF Worker 查询域名失败 HTTP {resp.status_code}",
                "error_code": _map_cf_http_error(resp.status_code, resp.text),
            }

        try:
            data = resp.json()
        except Exception:
            return {
                "success": False,
                "error": "CF Worker 返回非 JSON 响应",
                "error_code": "UPSTREAM_BAD_PAYLOAD",
            }

        # CF Worker open_api/settings 返回 domains 列表（v1.5.0+）
        raw_domains: list[Any] = data.get("domains") or data.get("defaultDomains") or []
        default_domains: list[Any] = data.get("defaultDomains") or []
        raw_send_mail_domains = data.get("sendMailDomains")
        send_mail_domains = (
            _normalize_send_mail_domains(raw_send_mail_domains) if isinstance(raw_send_mail_domains, list) else None
        )

        # 过滤有效域名
        domains = [str(d).strip() for d in raw_domains if str(d or "").strip()]
        # 默认域名：优先取 defaultDomains 第一个
        default_domain = ""
        if default_domains:
            default_domain = str(default_domains[0] or "").strip()
        elif domains:
            default_domain = domains[0]

        return {
            "success": True,
            "domains": domains,
            "default_domain": default_domain,
            "send_mail_domains": send_mail_domains,
            "title": str(data.get("title") or ""),
            "version": str(data.get("version") or ""),
            "raw": data,
        }
