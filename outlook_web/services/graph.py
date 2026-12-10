from __future__ import annotations

import hashlib
import re
import threading
import time
from typing import Any, Dict, List, Optional, Tuple

import requests

from outlook_web.errors import build_error_payload
from outlook_web.services.http import get_response_details

# Token 端点
TOKEN_URL_TEMPLATE = "https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token"
TOKEN_URL_GRAPH = TOKEN_URL_TEMPLATE.format(tenant="common")
DEFAULT_GRAPH_SCOPE = "https://graph.microsoft.com/.default"
# 部分历史 refresh token 只允许重新申请原始的委托权限集合；
# 对这类 token 请求 .default 会返回 AADSTS90023。
DEFAULT_GRAPH_NAMED_SCOPE = "https://graph.microsoft.com/Mail.Read offline_access"
GRAPH_MAIL_READ_SCOPES = ("Mail.Read", "Mail.ReadWrite")

# Graph API 返回 401 时表示账号授权失效（与 token endpoint 失败不同）
GRAPH_AUTH_EXPIRED_STATUS = 401


def build_proxies(proxy_url: str) -> Optional[Dict[str, str]]:
    """构建 requests 的 proxies 参数"""
    if not proxy_url:
        return None
    return {"http": proxy_url, "https": proxy_url}


# 读信路径的 access token 进程内缓存：有效期内复用，避免每次请求都向微软兑换 refresh_token。
# 仅缓存 token 字符串与 scope，条数有上限，过期即清，不落盘。
_TOKEN_CACHE_MAX_ENTRIES = 256
_TOKEN_CACHE_EXPIRY_MARGIN_SECONDS = 300
_token_cache: Dict[str, Tuple[float, str, str]] = {}
_token_cache_lock = threading.Lock()


def _token_cache_key(client_id: str, refresh_token: str) -> str:
    raw = f"{client_id or ''}:{refresh_token or ''}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def _get_cached_access_token(client_id: str, refresh_token: str) -> Optional[Tuple[str, str]]:
    key = _token_cache_key(client_id, refresh_token)
    with _token_cache_lock:
        entry = _token_cache.get(key)
        if not entry:
            return None
        expires_at, access_token, scope = entry
        if expires_at <= time.monotonic():
            _token_cache.pop(key, None)
            return None
        return access_token, scope


def _store_cached_access_token(
    client_id: str,
    refresh_tokens: List[str],
    access_token: str,
    scope: str,
    expires_in: Any,
) -> None:
    try:
        ttl = int(expires_in) - _TOKEN_CACHE_EXPIRY_MARGIN_SECONDS
    except (TypeError, ValueError):
        return
    if ttl <= 0 or not access_token:
        return
    now = time.monotonic()
    with _token_cache_lock:
        for key in [k for k, entry in _token_cache.items() if entry[0] <= now]:
            _token_cache.pop(key, None)
        # 刷新令牌可能轮换：同时按旧/新 refresh_token 登记，调用方落库新令牌后仍能命中
        for refresh_token in refresh_tokens:
            if not refresh_token:
                continue
            while len(_token_cache) >= _TOKEN_CACHE_MAX_ENTRIES:
                _token_cache.pop(next(iter(_token_cache)))
            _token_cache[_token_cache_key(client_id, refresh_token)] = (now + ttl, access_token, scope)


def invalidate_cached_access_token(client_id: str, refresh_token: str) -> None:
    """Graph 返回 401 时清除缓存，下次请求重新兑换 token。"""
    with _token_cache_lock:
        entry = _token_cache.pop(_token_cache_key(client_id, refresh_token), None)
        if not entry:
            return
        # 同一 access token 可能以旧/新 refresh_token 两个键登记，一并清除
        for key in [k for k, cached in _token_cache.items() if cached[1] == entry[1]]:
            _token_cache.pop(key, None)


def build_token_url(tenant: str | None = None) -> str:
    """按 tenant 生成 Microsoft OAuth token endpoint。"""
    normalized_tenant = (tenant or "common").strip() or "common"
    return TOKEN_URL_TEMPLATE.format(tenant=normalized_tenant)


def _is_aadsts90023_response(response: Any) -> bool:
    """判断 token endpoint 是否返回需要命名 scope 的 AADSTS90023。"""
    try:
        payload = response.json()
    except Exception:
        payload = {}
    if not isinstance(payload, dict):
        return False

    error_code = str(payload.get("error") or "").strip().lower()
    raw_error_codes = payload.get("error_codes")
    if isinstance(raw_error_codes, (list, tuple, set)):
        error_codes = raw_error_codes
    elif raw_error_codes:
        error_codes = [raw_error_codes]
    else:
        error_codes = []
    description = str(payload.get("error_description") or "").lower()
    exact_code = re.compile(r"(?<!\d)(?:aadsts)?90023(?!\d)", re.IGNORECASE)
    return (
        bool(exact_code.search(description))
        or bool(exact_code.search(error_code))
        or 90023 in error_codes
        or "90023" in {str(item).strip() for item in error_codes}
    )


def get_access_token_graph_result(
    client_id: str,
    refresh_token: str,
    proxy_url: str = None,
    *,
    session: Optional[requests.Session] = None,
    timeout: int = 30,
) -> Dict[str, Any]:
    """获取 Graph API access_token（包含错误详情）"""
    cached = _get_cached_access_token(client_id, refresh_token)
    if cached:
        # 命中缓存时没有发生令牌兑换，因此不返回新的 refresh_token，调用方无需落库
        return {
            "success": True,
            "access_token": cached[0],
            "refresh_token": None,
            "new_refresh_token": None,
            "scope": cached[1],
        }
    try:
        proxies = build_proxies(proxy_url)
        http = session or requests
        requested_scope = DEFAULT_GRAPH_SCOPE
        token_data = {
            "client_id": client_id,
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
            "scope": requested_scope,
        }
        res = http.post(
            TOKEN_URL_GRAPH,
            data=token_data,
            timeout=timeout,
            proxies=proxies,
        )

        # 保留 .default 作为首选，兼容现有账号；仅在 Microsoft 明确返回
        # AADSTS90023 时改用委托 Mail.Read，避免改变其它错误的语义。
        if res.status_code != 200 and _is_aadsts90023_response(res):
            requested_scope = DEFAULT_GRAPH_NAMED_SCOPE
            token_data["scope"] = requested_scope
            res = http.post(
                TOKEN_URL_GRAPH,
                data=token_data,
                timeout=timeout,
                proxies=proxies,
            )

        if res.status_code != 200:
            details = get_response_details(res)
            return {
                "success": False,
                "error": build_error_payload(
                    "GRAPH_TOKEN_FAILED",
                    "获取访问令牌失败",
                    "GraphAPIError",
                    res.status_code,
                    details,
                ),
            }

        payload = res.json()
        access_token = payload.get("access_token")
        if not access_token:
            return {
                "success": False,
                "error": build_error_payload(
                    "GRAPH_TOKEN_MISSING",
                    "获取访问令牌失败",
                    "GraphAPIError",
                    res.status_code,
                    payload,
                ),
            }

        # 根据 Microsoft Learn 文档：refresh token 可能会在每次使用时"自我替换"，应保存新的 refresh_token（如有）。
        new_refresh_token = payload.get("refresh_token")
        _store_cached_access_token(
            client_id,
            [refresh_token, new_refresh_token],
            access_token,
            str(payload.get("scope", "")),
            payload.get("expires_in"),
        )
        return {
            "success": True,
            "access_token": access_token,
            "refresh_token": new_refresh_token,
            "new_refresh_token": new_refresh_token,
            "scope": payload.get("scope", ""),
        }
    except Exception as exc:
        return {
            "success": False,
            "error": build_error_payload(
                "GRAPH_TOKEN_EXCEPTION",
                "获取访问令牌失败",
                type(exc).__name__,
                500,
                str(exc),
            ),
        }


def has_mail_read_permission(scope: Any) -> bool:
    scope_str = str(scope or "")
    return any(mail_scope in scope_str for mail_scope in GRAPH_MAIL_READ_SCOPES)


def get_access_token_graph(client_id: str, refresh_token: str, proxy_url: str = None) -> Optional[str]:
    """获取 Graph API access_token"""
    result = get_access_token_graph_result(client_id, refresh_token, proxy_url)
    if result.get("success"):
        return result.get("access_token")
    return None


def get_emails_graph(
    client_id: str,
    refresh_token: str,
    folder: str = "inbox",
    skip: int = 0,
    top: int = 20,
    proxy_url: str = None,
) -> Dict[str, Any]:
    """使用 Graph API 获取邮件列表（支持分页和文件夹选择）"""
    token_result = get_access_token_graph_result(client_id, refresh_token, proxy_url)
    if not token_result.get("success"):
        return {"success": False, "error": token_result.get("error")}

    access_token = token_result.get("access_token")
    scope = token_result.get("scope", "")
    if not has_mail_read_permission(scope):
        return {
            "success": False,
            "auth_expired": True,
            "no_mail_permission": True,
            "error": build_error_payload(
                "NO_MAIL_PERMISSION",
                "此账号未授予邮件读取权限 (scope 中不含 Mail.Read)",
                "PermissionError",
                403,
                f"scope={scope}",
            ),
        }

    try:
        folder_map = {
            "inbox": "inbox",
            "junkemail": "junkemail",
            "sentitems": "sentitems",
            "deleteditems": "deleteditems",
            "trash": "deleteditems",
        }
        folder_name = folder_map.get((folder or "").lower(), "inbox")

        url = f"https://graph.microsoft.com/v1.0/me/mailFolders/{folder_name}/messages"
        params = {
            "$top": top,
            "$skip": skip,
            "$select": "id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview",
            "$orderby": "receivedDateTime desc",
        }
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Prefer": "outlook.body-content-type='text'",
        }

        proxies = build_proxies(proxy_url)
        res = requests.get(url, headers=headers, params=params, timeout=30, proxies=proxies)

        if res.status_code != 200:
            if res.status_code == GRAPH_AUTH_EXPIRED_STATUS:
                invalidate_cached_access_token(client_id, refresh_token)
            details = get_response_details(res)
            return {
                "success": False,
                "auth_expired": res.status_code == GRAPH_AUTH_EXPIRED_STATUS,
                "error": build_error_payload(
                    "EMAIL_FETCH_FAILED",
                    "获取邮件失败，请检查账号配置",
                    "GraphAPIError",
                    res.status_code,
                    details,
                ),
            }

        return {
            "success": True,
            "emails": res.json().get("value", []),
            "new_refresh_token": token_result.get("refresh_token"),
        }
    except Exception as exc:
        return {
            "success": False,
            "error": build_error_payload(
                "EMAIL_FETCH_FAILED",
                "获取邮件失败，请检查账号配置",
                type(exc).__name__,
                500,
                str(exc),
            ),
        }


def get_emails_graph_with_access_token(
    access_token: str,
    folder: str = "inbox",
    top: int = 20,
    proxy_url: str = None,
    *,
    search_query: Optional[str] = None,
    include_body: bool = False,
    session: Optional[requests.Session] = None,
    timeout: int = 20,
) -> Dict[str, Any]:
    """使用已有 access token 读取文件夹，供批量检索复用连接和授权。"""
    folder_map = {
        "inbox": "inbox",
        "junkemail": "junkemail",
        "sentitems": "sentitems",
        "deleteditems": "deleteditems",
        "trash": "deleteditems",
    }
    folder_name = folder_map.get((folder or "").lower(), "inbox")
    selected_fields = "id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview"
    if include_body:
        selected_fields += ",body"

    params: Dict[str, Any] = {
        "$top": max(1, min(int(top or 20), 50)),
        "$select": selected_fields,
    }
    if search_query:
        params["$search"] = f'"{search_query}"'
    else:
        params["$orderby"] = "receivedDateTime desc"

    headers = {
        "Authorization": f"Bearer {access_token}",
        "Prefer": "outlook.body-content-type='text'",
    }
    url = f"https://graph.microsoft.com/v1.0/me/mailFolders/{folder_name}/messages"

    try:
        http = session or requests
        response = http.get(
            url,
            headers=headers,
            params=params,
            timeout=timeout,
            proxies=build_proxies(proxy_url),
        )
        if response.status_code != 200:
            return {
                "success": False,
                "auth_expired": response.status_code == GRAPH_AUTH_EXPIRED_STATUS,
                "status_code": response.status_code,
                "error": build_error_payload(
                    "EMAIL_SEARCH_FAILED",
                    "检索邮件失败",
                    "GraphAPIError",
                    response.status_code,
                    get_response_details(response),
                ),
            }
        return {"success": True, "emails": response.json().get("value", [])}
    except Exception as exc:
        return {
            "success": False,
            "error": build_error_payload(
                "EMAIL_SEARCH_FAILED",
                "检索邮件失败",
                type(exc).__name__,
                500,
                str(exc),
            ),
        }


def get_email_detail_graph(
    client_id: str,
    refresh_token: str,
    message_id: str,
    proxy_url: str = None,
) -> Optional[Dict]:
    """使用 Graph API 获取邮件详情"""
    access_token = get_access_token_graph(client_id, refresh_token, proxy_url)
    if not access_token:
        return None

    try:
        url = f"https://graph.microsoft.com/v1.0/me/messages/{message_id}"
        params = {
            "$select": "id,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,hasAttachments,body,bodyPreview"
        }
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Prefer": "outlook.body-content-type='html'",
        }

        proxies = build_proxies(proxy_url)
        res = requests.get(url, headers=headers, params=params, timeout=30, proxies=proxies)

        if res.status_code != 200:
            if res.status_code == GRAPH_AUTH_EXPIRED_STATUS:
                invalidate_cached_access_token(client_id, refresh_token)
            return None

        return res.json()
    except Exception:
        return None


def get_email_raw_graph(
    client_id: str,
    refresh_token: str,
    message_id: str,
    proxy_url: str = None,
) -> Optional[str]:
    """使用 Graph API 获取邮件 MIME RAW 内容。"""
    access_token = get_access_token_graph(client_id, refresh_token, proxy_url)
    if not access_token:
        return None

    try:
        url = f"https://graph.microsoft.com/v1.0/me/messages/{message_id}/$value"
        headers = {
            "Authorization": f"Bearer {access_token}",
        }

        proxies = build_proxies(proxy_url)
        res = requests.get(url, headers=headers, timeout=30, proxies=proxies)

        if res.status_code != 200:
            if res.status_code == GRAPH_AUTH_EXPIRED_STATUS:
                invalidate_cached_access_token(client_id, refresh_token)
            return None

        res.encoding = res.encoding or "utf-8"
        return res.text
    except Exception:
        return None


def test_refresh_token(client_id: str, refresh_token: str, proxy_url: str = None) -> tuple[bool, str | None]:
    """测试 refresh token 是否有效，返回 (是否成功, 错误信息)"""
    ok, err, _new_refresh_token = test_refresh_token_with_rotation(client_id, refresh_token, proxy_url)
    return ok, err


def test_refresh_token_with_rotation(
    client_id: str,
    refresh_token: str,
    proxy_url: str = None,
    *,
    tenant: str = "common",
    scope: str = DEFAULT_GRAPH_SCOPE,
    max_retries: int = 3,
) -> tuple[bool, str | None, str | None]:
    """测试 refresh token 是否有效；如服务端返回新的 refresh_token，则一并返回（用于滚动更新）。
    支持指数退避重试，遇到 429 时优先读取 Retry-After 头。"""
    import time

    proxies = build_proxies(proxy_url)
    resolved_scope = (scope or DEFAULT_GRAPH_SCOPE).strip() or DEFAULT_GRAPH_SCOPE
    url = build_token_url(tenant)
    data = {
        "client_id": client_id,
        "grant_type": "refresh_token",
        "refresh_token": refresh_token,
        "scope": resolved_scope,
    }

    last_error_msg = None
    for attempt in range(max_retries + 1):
        try:
            res = requests.post(url, data=data, timeout=15, proxies=proxies)

            if res.status_code != 200 and resolved_scope == DEFAULT_GRAPH_SCOPE and _is_aadsts90023_response(res):
                data["scope"] = DEFAULT_GRAPH_NAMED_SCOPE
                res = requests.post(url, data=data, timeout=15, proxies=proxies)

            if res.status_code == 200:
                try:
                    payload = res.json()
                except Exception:
                    payload = {}
                new_refresh_token = payload.get("refresh_token")
                return True, None, new_refresh_token

            # 429 限流：读取 Retry-After 并退避
            if res.status_code == 429:
                retry_after = None
                try:
                    retry_after = int(res.headers.get("Retry-After", 0))
                except Exception:
                    retry_after = None
                wait = retry_after if retry_after else (2**attempt)
                last_error_msg = f"请求被限流 (429)，{wait}s 后重试"
                if attempt < max_retries:
                    time.sleep(wait)
                    continue

            try:
                error_data = res.json()
            except Exception:
                error_data = {}
            error_msg = None
            if isinstance(error_data, dict):
                error_msg = error_data.get("error_description") or error_data.get("error")
            if not error_msg:
                details = get_response_details(res)
                error_msg = str(details)[:800] if details is not None else "未知错误"
            last_error_msg = str(error_msg)
            # 非 429 的明确错误响应（如 400/401/403）不需要重试，直接返回
            return False, last_error_msg, None
        except Exception as e:
            last_error_msg = f"请求异常: {str(e)}"
            if attempt < max_retries:
                time.sleep(2**attempt)
                continue
            return False, last_error_msg, None

    return False, last_error_msg or "请求失败", None


def delete_emails_graph(
    client_id: str,
    refresh_token: str,
    message_ids: List[str],
    proxy_url: str = None,
) -> Dict[str, Any]:
    """通过 Graph API 批量删除邮件（永久删除）"""
    token_result = get_access_token_graph_result(client_id, refresh_token, proxy_url)
    if not token_result.get("success"):
        return {"success": False, "error": token_result.get("error")}

    access_token = token_result.get("access_token")
    if not access_token:
        return {
            "success": False,
            "error": build_error_payload(
                "GRAPH_TOKEN_FAILED",
                "获取访问令牌失败",
                "GraphAPIError",
                500,
                "empty_access_token",
            ),
        }

    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json",
    }

    # Graph API batch 请求每次最多 20
    batch_size = 20
    success_count = 0
    failed_count = 0
    errors: List[str] = []

    for i in range(0, len(message_ids), batch_size):
        batch = message_ids[i : i + batch_size]

        batch_requests = []
        for idx, msg_id in enumerate(batch):
            batch_requests.append({"id": str(idx), "method": "DELETE", "url": f"/me/messages/{msg_id}"})

        try:
            proxies = build_proxies(proxy_url)
            response = requests.post(
                "https://graph.microsoft.com/v1.0/$batch",
                headers=headers,
                json={"requests": batch_requests},
                timeout=30,
                proxies=proxies,
            )

            if response.status_code == 200:
                results = response.json().get("responses", [])
                for res in results:
                    if res.get("status") in [200, 204]:
                        success_count += 1
                    else:
                        if res.get("status") == GRAPH_AUTH_EXPIRED_STATUS:
                            invalidate_cached_access_token(client_id, refresh_token)
                        failed_count += 1
                        try:
                            errors.append(f"Msg ID: {batch[int(res['id'])]}, Status: {res.get('status')}")
                        except Exception:
                            errors.append(f"Status: {res.get('status')}")
            else:
                if response.status_code == GRAPH_AUTH_EXPIRED_STATUS:
                    invalidate_cached_access_token(client_id, refresh_token)
                failed_count += len(batch)
                errors.append(f"Batch request failed: {response.text}")
        except Exception as e:
            failed_count += len(batch)
            errors.append(f"Network error: {str(e)}")

    result: Dict[str, Any] = {
        "success": success_count > 0,
        "partial_success": success_count > 0 and failed_count > 0,
        "success_count": success_count,
        "failed_count": failed_count,
        "errors": errors,
    }

    if not result["success"]:
        result["error"] = build_error_payload(
            "EMAIL_DELETE_FAILED",
            "删除邮件失败",
            "GraphAPIError",
            502,
            {"failed_count": failed_count, "errors": errors[:10]},
        )

    return result
