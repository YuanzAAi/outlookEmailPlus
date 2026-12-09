from __future__ import annotations

from pathlib import Path
from typing import Any

from flask import Response, g, jsonify, redirect, render_template, request, send_from_directory, session, url_for

from outlook_web.errors import build_error_payload
from outlook_web.repositories import settings as settings_repo
from outlook_web.security.auth import (
    check_rate_limit,
    get_client_ip,
    login_required,
    record_login_failure,
    reset_login_attempts,
)
from outlook_web.security.crypto import verify_password

# ==================== 页面路由 ====================


def login() -> Any:
    """登录页面"""
    if request.method == "POST":
        try:
            # 获取客户端 IP
            client_ip = get_client_ip()

            # 检查速率限制
            allowed, remaining_time = check_rate_limit(client_ip)
            if not allowed:
                trace_id_value = None
                try:
                    trace_id_value = getattr(g, "trace_id", None)
                except Exception:
                    trace_id_value = None
                error_payload = build_error_payload(
                    code="LOGIN_RATE_LIMITED",
                    message=f"登录失败次数过多，请在 {remaining_time} 秒后重试",
                    err_type="RateLimitError",
                    status=429,
                    details=f"ip={client_ip}",
                    trace_id=trace_id_value,
                )
                return jsonify({"success": False, "error": error_payload}), 429

            data = request.json if request.is_json else request.form
            password = data.get("password", "")

            # 从数据库获取密码哈希
            stored_password = settings_repo.get_login_password()

            # 验证密码
            if verify_password(password, stored_password):
                # 登录成功，重置失败记录
                reset_login_attempts(client_ip)
                session["logged_in"] = True
                session.permanent = True
                session.modified = True  # 确保 Flask-Session 保存 session
                return jsonify({"success": True, "message": "登录成功"})
            else:
                # 登录失败，记录失败次数
                record_login_failure(client_ip)
                trace_id_value = None
                try:
                    trace_id_value = getattr(g, "trace_id", None)
                except Exception:
                    trace_id_value = None
                error_payload = build_error_payload(
                    code="LOGIN_INVALID_PASSWORD",
                    message="密码错误",
                    message_en="Invalid password",
                    err_type="AuthError",
                    status=401,
                    details=f"ip={client_ip}",
                    trace_id=trace_id_value,
                )
                return jsonify({"success": False, "error": error_payload}), 401
        except Exception as e:
            trace_id_value = None
            try:
                trace_id_value = getattr(g, "trace_id", None)
            except Exception:
                trace_id_value = None
            from flask import current_app

            try:
                current_app.logger.exception("Login error trace_id=%s", trace_id_value or "unknown")
            except Exception:
                pass
            error_payload = build_error_payload(
                code="LOGIN_FAILED",
                message="登录处理失败",
                err_type="AuthError",
                status=500,
                details=str(e),
                trace_id=trace_id_value,
            )
            return jsonify({"success": False, "error": error_payload}), 500

    # GET 请求返回登录页面
    return render_template("login.html")


def logout() -> Any:
    """退出登录"""
    session.pop("logged_in", None)
    return redirect(url_for("pages.login"))


def image_asset(filename: str) -> Any:
    """提供仓库 img/ 目录中的静态图片资源。"""
    img_dir = Path(__file__).resolve().parents[2] / "img"
    return send_from_directory(str(img_dir), filename)


# 复刻侧边栏 .sidebar-logo .logo-mark（#B85C38 -> #C8963E 渐变圆角方块 + 📬），
# 避免 Docker 镜像排除 img/ 后 favicon 404，也不增加任何静态图片体积。
_SITE_FAVICON_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 36 36">'
    "<defs>"
    '<linearGradient id="g" x1="0%" y1="0%" x2="100%" y2="100%">'
    '<stop offset="0%" stop-color="#B85C38"/>'
    '<stop offset="100%" stop-color="#C8963E"/>'
    "</linearGradient>"
    "</defs>"
    '<rect width="36" height="36" rx="9" fill="url(#g)"/>'
    '<text x="50%" y="54%" dominant-baseline="central" text-anchor="middle" font-size="21">📬</text>'
    "</svg>"
)


def favicon() -> Any:
    """站点 favicon，返回与侧边栏 Logo 一致的内联 SVG。"""
    return Response(
        _SITE_FAVICON_SVG,
        mimetype="image/svg+xml",
        headers={"Cache-Control": "public, max-age=86400"},
    )


@login_required
def index() -> Any:
    """主页"""
    return render_template("index.html")


def get_csrf_token() -> Any:
    """获取CSRF Token"""
    from outlook_web.security.csrf import CSRF_AVAILABLE, generate_csrf

    if CSRF_AVAILABLE:
        token = generate_csrf()
        return jsonify({"csrf_token": token})
    else:
        return jsonify({"csrf_token": None, "csrf_disabled": True})
