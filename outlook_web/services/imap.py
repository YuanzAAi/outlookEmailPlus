from __future__ import annotations

import email
import hashlib
import imaplib
import logging
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from email.header import decode_header
from typing import Any, Dict, List, Optional

import requests

from outlook_web.errors import build_error_payload
from outlook_web.services.graph import get_access_token_graph
from outlook_web.services.http import get_response_details
from outlook_web.services.verification_code_extraction import html_to_visible_text

_LOGGER = logging.getLogger(__name__)

# Token 端点
TOKEN_URL_IMAP = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"

# IMAP 服务器配置
IMAP_SERVER_NEW = "outlook.live.com"
IMAP_PORT = 993
# 连接与读写超时，避免握手或 FETCH 卡住时请求线程永久阻塞
IMAP_TIMEOUT_SECONDS = 30

_token_cache: Dict[str, tuple] = {}
_token_cache_lock = threading.Lock()
_token_request_locks: Dict[str, threading.Lock] = {}


def decode_header_value(header_value: str) -> str:
    """解码邮件头字段"""
    if not header_value:
        return ""
    try:
        decoded_parts = decode_header(str(header_value))
        decoded_string = ""
        for part, charset in decoded_parts:
            if isinstance(part, bytes):
                try:
                    decoded_string += part.decode(charset if charset else "utf-8", "replace")
                except (LookupError, UnicodeDecodeError):
                    decoded_string += part.decode("utf-8", "replace")
            else:
                decoded_string += str(part)
        return decoded_string
    except Exception:
        return str(header_value) if header_value else ""


def get_email_body(msg) -> str:
    """提取邮件正文

    优先返回 text/plain，但如果内容太短（<20字符），则回退到 text/html。
    这解决了 Figma 等服务的邮件问题：它们的 text/plain 部分可能几乎为空，
    而正文内容都在 text/html 部分。
    """
    plain_text = ""
    html_text = ""

    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            content_disposition = str(part.get("Content-Disposition", ""))

            if "attachment" in content_disposition:
                continue

            if content_type == "text/plain" and not plain_text:
                try:
                    payload = part.get_payload(decode=True)
                    charset = part.get_content_charset() or "utf-8"
                    plain_text = payload.decode(charset, errors="replace")
                except Exception:
                    continue
            elif content_type == "text/html" and not html_text:
                try:
                    payload = part.get_payload(decode=True)
                    charset = part.get_content_charset() or "utf-8"
                    html_text = payload.decode(charset, errors="replace")
                except Exception:
                    continue

            if plain_text and html_text:
                break
    else:
        try:
            payload = msg.get_payload(decode=True)
            charset = msg.get_content_charset() or "utf-8"
            content = payload.decode(charset, errors="replace")
            if msg.get_content_type() == "text/html":
                html_text = content
            else:
                plain_text = content
        except Exception:
            plain_text = str(msg.get_payload())

    # 如果 text/plain 太短（<20字符），回退到 text/html
    # 这解决了 Figma 等服务的邮件问题
    if len(plain_text.strip()) >= 20:
        return plain_text
    if html_text:
        return html_to_visible_text(html_text)
    return plain_text


def get_email_body_and_type(msg) -> tuple:
    """提取邮件正文和类型（用于需要区分 HTML/Text 的场景）

    返回 (body, body_type) 元组：
    - body: 邮件正文内容
    - body_type: "html" 或 "text"
    """
    plain_text = ""
    html_text = ""

    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            content_disposition = str(part.get("Content-Disposition", ""))

            if "attachment" in content_disposition:
                continue

            if content_type == "text/plain" and not plain_text:
                try:
                    payload = part.get_payload(decode=True)
                    charset = part.get_content_charset() or "utf-8"
                    plain_text = payload.decode(charset, errors="replace")
                except Exception:
                    continue
            elif content_type == "text/html" and not html_text:
                try:
                    payload = part.get_payload(decode=True)
                    charset = part.get_content_charset() or "utf-8"
                    html_text = payload.decode(charset, errors="replace")
                except Exception:
                    continue

            if plain_text and html_text:
                break
    else:
        try:
            payload = msg.get_payload(decode=True)
            charset = msg.get_content_charset() or "utf-8"
            content = payload.decode(charset, errors="replace")
            if msg.get_content_type() == "text/html":
                html_text = content
            else:
                plain_text = content
        except Exception:
            plain_text = str(msg.get_payload())

    # 如果 text/plain 太短（<20字符），回退到 text/html
    if len(plain_text.strip()) >= 20:
        return plain_text, "text"
    return html_text or plain_text, "html" if html_text else "text"


def _select_folder(connection, folder: str, *, readonly: bool = True) -> Optional[str]:
    folder_map = {
        "inbox": ["INBOX"],
        "junk": ["Junk", "Junk Email", "Spam", "垃圾邮件"],
        "junkemail": ["Junk", "Junk Email", "Spam", "垃圾邮件"],
        "deleteditems": ["Deleted", "Deleted Items", "Trash", "已删除邮件"],
        "trash": ["Deleted", "Deleted Items", "Trash", "已删除邮件"],
    }
    candidates = folder_map.get((folder or "").lower(), [folder or "INBOX"])
    for candidate in candidates:
        for select_target in (f'"{candidate}"', candidate):
            try:
                status, _ = connection.select(select_target, readonly=readonly)
                if status == "OK":
                    return candidate
            except Exception:
                continue
    return None


def _get_html_body(msg) -> str:
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/html":
                payload = part.get_payload(decode=True)
                if payload:
                    charset = part.get_content_charset() or "utf-8"
                    return payload.decode(charset, errors="replace")
    else:
        if msg.get_content_type() == "text/html":
            payload = msg.get_payload(decode=True)
            if payload:
                return payload.decode(msg.get_content_charset() or "utf-8", errors="replace")
    return ""


def _parse_batch_fetch_response(all_data: list) -> List[tuple]:
    results = []
    for item in all_data:
        header = None
        raw_email = None

        if isinstance(item, tuple) and len(item) == 2:
            first, second = item
            if isinstance(first, (bytes, bytearray)) and isinstance(second, (bytes, bytearray)):
                header = bytes(first)
                raw_email = bytes(second)
            elif isinstance(first, tuple) and len(first) == 2:
                nested_header, nested_raw = first
                if isinstance(nested_header, (bytes, bytearray)) and isinstance(nested_raw, (bytes, bytearray)):
                    header = bytes(nested_header)
                    raw_email = bytes(nested_raw)

        if not isinstance(header, (bytes, bytearray)) or not isinstance(raw_email, (bytes, bytearray)):
            continue

        msg_id_str = header.split(b" ", 1)[0].decode("ascii", errors="ignore").strip()
        if not msg_id_str:
            continue
        results.append((msg_id_str, raw_email))
    return results


def _make_cache_key(client_id: str, refresh_token: str) -> str:
    rt_hash = hashlib.sha256(refresh_token.encode("utf-8")).hexdigest()[:16]
    return f"{client_id}:{rt_hash}"


def _get_token_request_lock(cache_key: str) -> threading.Lock:
    with _token_cache_lock:
        lock = _token_request_locks.get(cache_key)
        if lock is None:
            lock = threading.Lock()
            _token_request_locks[cache_key] = lock
        return lock


def clear_imap_token_cache(client_id: str = None) -> None:
    with _token_cache_lock:
        if client_id is None:
            _token_cache.clear()
            _token_request_locks.clear()
        else:
            keys_to_remove = {
                key for key in (*_token_cache.keys(), *_token_request_locks.keys()) if key.startswith(f"{client_id}:")
            }
            for key in keys_to_remove:
                _token_cache.pop(key, None)
                _token_request_locks.pop(key, None)


def get_access_token_imap_result(client_id: str, refresh_token: str) -> Dict[str, Any]:
    """获取 IMAP access_token（包含错误详情）"""
    cache_key = _make_cache_key(client_id, refresh_token)
    with _token_cache_lock:
        cached = _token_cache.get(cache_key)
        if cached:
            access_token, expires_at = cached
            if time.monotonic() < expires_at:
                return {"success": True, "access_token": access_token}

    # 同一账号冷启动时只允许一个线程兑换 token；等待线程随后直接命中缓存。
    with _get_token_request_lock(cache_key):
        with _token_cache_lock:
            cached = _token_cache.get(cache_key)
            if cached:
                access_token, expires_at = cached
                if time.monotonic() < expires_at:
                    return {"success": True, "access_token": access_token}

        try:
            res = requests.post(
                TOKEN_URL_IMAP,
                data={
                    "client_id": client_id,
                    "grant_type": "refresh_token",
                    "refresh_token": refresh_token,
                    "scope": "https://outlook.office.com/IMAP.AccessAsUser.All offline_access",
                },
                timeout=30,
            )

            if res.status_code != 200:
                details = get_response_details(res)
                return {
                    "success": False,
                    "error": build_error_payload(
                        "IMAP_TOKEN_FAILED",
                        "获取访问令牌失败",
                        "IMAPError",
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
                        "IMAP_TOKEN_MISSING",
                        "获取访问令牌失败",
                        "IMAPError",
                        res.status_code,
                        payload,
                    ),
                }

            expires_in = int(payload.get("expires_in", 3599))
            ttl = max(0, expires_in - 60)
            with _token_cache_lock:
                now = time.monotonic()
                # 刷新令牌轮换后旧键不再被访问：写入时顺带清理过期 token，避免进程内缓存持续增长
                for key in [k for k, (_, exp) in _token_cache.items() if exp <= now]:
                    _token_cache.pop(key, None)
                _token_cache[cache_key] = (access_token, now + ttl)

            return {"success": True, "access_token": access_token}
        except Exception as exc:
            return {
                "success": False,
                "error": build_error_payload(
                    "IMAP_TOKEN_EXCEPTION",
                    "获取访问令牌失败",
                    type(exc).__name__,
                    500,
                    str(exc),
                ),
            }


def get_access_token_imap(client_id: str, refresh_token: str) -> Optional[str]:
    """获取 IMAP access_token"""
    result = get_access_token_imap_result(client_id, refresh_token)
    if result.get("success"):
        return result.get("access_token")
    return None


def get_emails_imap(
    account: str,
    client_id: str,
    refresh_token: str,
    folder: str = "inbox",
    skip: int = 0,
    top: int = 20,
) -> Dict[str, Any]:
    """使用 IMAP 获取邮件列表（支持分页和文件夹选择）- 默认使用新版服务器"""
    return get_emails_imap_with_server(account, client_id, refresh_token, folder, skip, top, IMAP_SERVER_NEW)


def get_emails_imap_with_server(
    account: str,
    client_id: str,
    refresh_token: str,
    folder: str = "inbox",
    skip: int = 0,
    top: int = 20,
    server: str = IMAP_SERVER_NEW,
    include_search_body: bool = False,
) -> Dict[str, Any]:
    """使用 IMAP 获取邮件列表（支持分页、文件夹选择和服务器选择）"""
    token_result = get_access_token_imap_result(client_id, refresh_token)
    if not token_result.get("success"):
        return {"success": False, "error": token_result.get("error")}

    access_token = token_result.get("access_token")

    connection = None
    try:
        connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT_SECONDS)
        auth_string = f"user={account}\1auth=Bearer {access_token}\1\1".encode("utf-8")
        connection.authenticate("XOAUTH2", lambda x: auth_string)

        selected_folder = _select_folder(connection, folder)

        if not selected_folder:
            try:
                status, folder_list = connection.list()
                available_folders = []
                if status == "OK" and folder_list:
                    for folder_item in folder_list:
                        if isinstance(folder_item, bytes):
                            available_folders.append(folder_item.decode("utf-8", errors="ignore"))
                        else:
                            available_folders.append(str(folder_item))

                error_details = {
                    "last_error": "select folder failed",
                    "tried_folder": folder,
                    "available_folders": available_folders[:10],
                }
            except Exception:
                error_details = {
                    "last_error": "select folder failed",
                    "tried_folder": folder,
                }

            return {
                "success": False,
                "error": build_error_payload(
                    "EMAIL_FETCH_FAILED",
                    "无法访问文件夹，请检查账号配置",
                    "IMAPSelectError",
                    500,
                    error_details,
                ),
            }

        status, messages = connection.search(None, "ALL")
        if status != "OK":
            _LOGGER.debug(
                "[PERF] imap_search | account=%s | server=%s | folder=%s | status=%s (非OK)",
                account,
                server,
                selected_folder,
                status,
            )
            return {
                "success": False,
                "error": build_error_payload(
                    "EMAIL_FETCH_FAILED",
                    "获取邮件失败，请检查账号配置",
                    "IMAPSearchError",
                    500,
                    f"search status={status}",
                ),
            }
        if not messages or not messages[0]:
            _LOGGER.debug(
                "[PERF] imap_search | account=%s | server=%s | folder=%s | total=0 (空信箱)",
                account,
                server,
                selected_folder,
            )
            return {"success": True, "emails": []}

        message_ids = messages[0].split()
        total = len(message_ids)
        start_idx = max(0, total - skip - top)
        end_idx = total - skip

        _LOGGER.debug(
            "[PERF] imap_search | account=%s | server=%s | folder=%s | total=%d | skip=%d | top=%d | slice=[%d:%d]",
            account,
            server,
            selected_folder,
            total,
            skip,
            top,
            start_idx,
            end_idx,
        )

        if start_idx >= end_idx:
            return {"success": True, "emails": []}

        paged_ids = message_ids[start_idx:end_idx][::-1]
        emails_data = []

        ids_str = b",".join(paged_ids)
        status, all_data = connection.fetch(ids_str, "(RFC822)")
        if status != "OK":
            _LOGGER.debug(
                "[PERF] imap_fetch | account=%s | batch fetch失败 status=%s",
                account,
                status,
            )
            return {"success": True, "emails": emails_data}

        for msg_id_str, raw_email in _parse_batch_fetch_response(all_data or []):
            try:
                msg = email.message_from_bytes(raw_email)
                body_preview = get_email_body(msg)
                item = {
                    "id": msg_id_str,
                    "subject": decode_header_value(msg.get("Subject", "无主题")),
                    "from": decode_header_value(msg.get("From", "未知发件人")),
                    "date": msg.get("Date", "未知时间"),
                    "body_preview": (body_preview[:200] + "..." if len(body_preview) > 200 else body_preview),
                }
                if include_search_body:
                    item["_search_body"] = body_preview
                emails_data.append(item)
            except Exception as fetch_err:
                _LOGGER.debug(
                    "[PERF] imap_fetch | account=%s | msg_id=%s | 解析失败: %s",
                    account,
                    msg_id_str,
                    fetch_err,
                )
                continue

        _LOGGER.debug(
            "[PERF] imap_result | account=%s | server=%s | fetched=%d / requested=%d",
            account,
            server,
            len(emails_data),
            len(paged_ids),
        )
        return {"success": True, "emails": emails_data}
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
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def fetch_and_detail_imap_with_server(
    account: str,
    client_id: str,
    refresh_token: str,
    folder: str = "inbox",
    skip: int = 0,
    top: int = 1,
    server: str = IMAP_SERVER_NEW,
) -> Dict[str, Any]:
    """一次 IMAP 连接完成邮件列表 + 最新一封详情。"""
    token_result = get_access_token_imap_result(client_id, refresh_token)
    if not token_result.get("success"):
        return {
            "success": False,
            "error": token_result.get("error"),
            "emails": [],
            "detail": None,
        }

    access_token = token_result["access_token"]
    connection = None

    try:
        connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT_SECONDS)
        auth_string = f"user={account}\x01auth=Bearer {access_token}\x01\x01".encode("utf-8")
        connection.authenticate("XOAUTH2", lambda x: auth_string)

        selected = _select_folder(connection, folder)
        if not selected:
            return {
                "success": False,
                "error": build_error_payload("FOLDER_NOT_FOUND", "文件夹选择失败", "IMAPError", 500, ""),
                "emails": [],
                "detail": None,
            }

        status, messages = connection.search(None, "ALL")
        if status != "OK" or not messages or not messages[0]:
            return {"success": True, "emails": [], "detail": None}

        message_ids = messages[0].split()
        total = len(message_ids)
        start_idx = max(0, total - skip - top)
        end_idx = total - skip
        if start_idx >= end_idx:
            return {"success": True, "emails": [], "detail": None}

        paged_ids = message_ids[start_idx:end_idx][::-1]
        emails_data: List[Dict[str, Any]] = []
        detail = None

        ids_str = b",".join(paged_ids)
        status, all_data = connection.fetch(ids_str, "(RFC822)")
        if status != "OK":
            return {"success": True, "emails": [], "detail": None}

        raw_by_id = {msg_id_str: raw_email for msg_id_str, raw_email in _parse_batch_fetch_response(all_data or [])}

        for i, msg_id in enumerate(paged_ids):
            msg_id_str = msg_id.decode("ascii", errors="ignore").strip()
            raw_email = raw_by_id.get(msg_id_str)
            if raw_email is None:
                continue

            msg = email.message_from_bytes(raw_email)
            body_preview = get_email_body(msg)
            email_item = {
                "id": msg_id_str,
                "subject": decode_header_value(msg.get("Subject", "无主题")),
                "from": decode_header_value(msg.get("From", "未知发件人")),
                "date": msg.get("Date", "未知时间"),
                "body_preview": body_preview[:200] + "..." if len(body_preview) > 200 else body_preview,
            }
            emails_data.append(email_item)

            if i == 0:
                raw_text = raw_email.decode("utf-8", errors="replace") if isinstance(raw_email, (bytes, bytearray)) else ""
                detail = {
                    "id": email_item["id"],
                    "subject": email_item["subject"],
                    "from": email_item["from"],
                    "to": decode_header_value(msg.get("To", "")),
                    "cc": decode_header_value(msg.get("Cc", "")),
                    "date": email_item["date"],
                    "body": get_email_body(msg),
                    "body_html": _get_html_body(msg),
                    "raw_content": raw_text,
                }

        return {"success": True, "emails": emails_data, "detail": detail}
    except imaplib.IMAP4.error as exc:
        return {
            "success": False,
            "error": build_error_payload("AUTH_FAILED", "IMAP认证失败", "IMAP4Error", 401, str(exc)),
            "emails": [],
            "detail": None,
        }
    except Exception as exc:
        return {
            "success": False,
            "error": build_error_payload(
                "EMAIL_FETCH_FAILED",
                "获取邮件失败",
                type(exc).__name__,
                500,
                str(exc),
            ),
            "emails": [],
            "detail": None,
        }
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def get_emails_imap_concurrent(
    account: str,
    client_id: str,
    refresh_token: str,
    folder: str = "inbox",
    skip: int = 0,
    top: int = 20,
    servers: tuple = (IMAP_SERVER_NEW, "outlook.office365.com"),
) -> Dict[str, Any]:
    """并发连接多台 IMAP 服务器，返回第一个成功结果。"""
    if len(servers) <= 1:
        return get_emails_imap_with_server(
            account,
            client_id,
            refresh_token,
            folder,
            skip,
            top,
            servers[0] if servers else IMAP_SERVER_NEW,
        )

    last_error = None
    with ThreadPoolExecutor(max_workers=len(servers)) as executor:
        futures = {
            executor.submit(
                get_emails_imap_with_server,
                account,
                client_id,
                refresh_token,
                folder,
                skip,
                top,
                server,
            ): server
            for server in servers
        }
        for future in as_completed(futures):
            result = future.result()
            if result.get("success"):
                return result
            last_error = result

    return last_error or {
        "success": False,
        "error": {"code": "ALL_SERVERS_FAILED", "message": "所有服务器连接失败"},
    }


def get_email_detail_imap(
    account: str,
    client_id: str,
    refresh_token: str,
    message_id: str,
    folder: str = "inbox",
) -> Optional[Dict]:
    """使用 IMAP 获取邮件详情（默认使用新版服务器）。"""
    return get_email_detail_imap_with_server(account, client_id, refresh_token, message_id, folder, IMAP_SERVER_NEW)


def get_email_detail_imap_with_server(
    account: str,
    client_id: str,
    refresh_token: str,
    message_id: str,
    folder: str = "inbox",
    server: str = IMAP_SERVER_NEW,
) -> Optional[Dict]:
    """使用 IMAP 获取邮件详情（支持指定服务器）。"""
    access_token = get_access_token_imap(client_id, refresh_token)
    if not access_token:
        return None

    connection = None
    try:
        connection = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT_SECONDS)
        auth_string = f"user={account}\1auth=Bearer {access_token}\1\1".encode("utf-8")
        connection.authenticate("XOAUTH2", lambda x: auth_string)

        folder_map = {
            "inbox": ['"INBOX"', "INBOX"],
            "junkemail": ['"Junk"', '"Junk Email"', "Junk", '"垃圾邮件"'],
            "deleteditems": [
                '"Deleted"',
                '"Deleted Items"',
                '"Trash"',
                "Deleted",
                '"已删除邮件"',
            ],
            "trash": [
                '"Deleted"',
                '"Deleted Items"',
                '"Trash"',
                "Deleted",
                '"已删除邮件"',
            ],
        }
        possible_folders = folder_map.get((folder or "").lower(), ['"INBOX"'])

        selected_folder = None
        for imap_folder in possible_folders:
            try:
                status, response = connection.select(imap_folder, readonly=True)
                if status == "OK":
                    selected_folder = imap_folder
                    break
            except Exception:
                continue

        if not selected_folder:
            return None

        fetch_id = message_id.encode() if isinstance(message_id, str) else message_id
        status, msg_data = connection.fetch(fetch_id, "(RFC822)")
        if status != "OK" or not msg_data or not msg_data[0]:
            return None

        raw_email = msg_data[0][1]
        msg = email.message_from_bytes(raw_email)

        raw_text = ""
        try:
            raw_text = raw_email.decode("utf-8", errors="replace") if isinstance(raw_email, (bytes, bytearray)) else ""
        except Exception:
            raw_text = ""

        body, body_type = get_email_body_and_type(msg)
        return {
            "id": message_id,
            "subject": decode_header_value(msg.get("Subject", "无主题")),
            "from": decode_header_value(msg.get("From", "未知发件人")),
            "to": decode_header_value(msg.get("To", "")),
            "cc": decode_header_value(msg.get("Cc", "")),
            "date": msg.get("Date", "未知时间"),
            "body": body,
            "body_type": body_type,
            "raw_content": raw_text,
        }
    except Exception:
        return None
    finally:
        if connection:
            try:
                connection.logout()
            except Exception:
                pass


def delete_emails_imap(
    email_addr: str,
    client_id: str,
    refresh_token: str,
    message_ids: List[str],
    server: str,
    folder: str = "inbox",
) -> Dict[str, Any]:
    """通过 IMAP 删除邮件（永久删除）。

    列表与详情返回的是 SEARCH 得到的序号，删除按同一序号标记（不能当作 UID）。
    序号在 expunge 后会重排：一旦发出 STORE，失败结果即标记 retryable=False，
    上层不得再用同一批序号换服务器重试，以免删到其他邮件。
    """
    seqs = [str(message_id or "").strip() for message_id in message_ids]
    invalid = [seq for seq in seqs if not seq.isdigit()]
    if invalid:
        return {
            "success": False,
            "success_count": 0,
            "failed_count": len(seqs),
            "errors": [f"{seq}: IMAP 邮件序号无效" for seq in invalid],
        }

    token_result = get_access_token_imap_result(client_id, refresh_token)
    if not token_result.get("success"):
        return {"success": False, "error": token_result.get("error") or "获取 Access Token 失败"}
    access_token = token_result.get("access_token")

    imap = None
    mutated = False
    try:
        auth_string = "user=%s\x01auth=Bearer %s\x01\x01" % (email_addr, access_token)

        imap = imaplib.IMAP4_SSL(server, IMAP_PORT, timeout=IMAP_TIMEOUT_SECONDS)
        imap.authenticate("XOAUTH2", lambda x: auth_string.encode("utf-8"))
        selected_folder = _select_folder(imap, folder, readonly=False)
        if not selected_folder:
            return {"success": False, "error": "无法访问目标文件夹"}

        flagged: List[str] = []
        errors = []
        for seq in seqs:
            mutated = True
            status, _ = imap.store(seq, "+FLAGS.SILENT", "(\\Deleted)")
            if status != "OK":
                errors.append(f"{seq}: 删除标记失败")
                break
            flagged.append(seq)
        if errors:
            # 尽力撤销本次已标记项（未 expunge，序号未变）
            for seq in flagged:
                imap.store(seq, "-FLAGS.SILENT", "(\\Deleted)")
            return {
                "success": False,
                "success_count": 0,
                "failed_count": len(seqs),
                "errors": errors,
                "retryable": False,
            }
        status, _ = imap.expunge()
        if status != "OK":
            return {"success": False, "error": "IMAP EXPUNGE 失败", "retryable": False}
        return {
            "success": True,
            "success_count": len(seqs),
            "failed_count": 0,
            "errors": [],
        }
    except Exception as e:
        return {"success": False, "error": str(e), "retryable": not mutated}
    finally:
        if imap:
            try:
                imap.logout()
            except Exception:
                pass
