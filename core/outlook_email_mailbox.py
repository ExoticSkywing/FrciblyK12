"""outlookEmailPlus 对外 API 邮箱 provider。"""
from __future__ import annotations

import html
import math
import re
import threading
import time
import uuid
from typing import Any
from urllib.parse import urlparse

import requests

from core.base_mailbox import BaseMailbox, MailboxAccount, _extract_verification_link
from core.tls import mark_session_insecure, suppress_insecure_request_warning


DEFAULT_CODE_PATTERN = r"(?<!#)(?<!\d)(\d{6})(?!\d)"
ALLOWED_FOLDERS = {"inbox", "junkemail", "deleteditems"}
TRANSIENT_CODES = {
    "MAIL_NOT_FOUND",
    "VERIFICATION_CODE_NOT_FOUND",
    "VERIFICATION_LINK_NOT_FOUND",
    "UPSTREAM_READ_FAILED",
    "PROXY_ERROR",
}
FATAL_CODES = {
    "UNAUTHORIZED",
    "API_KEY_NOT_CONFIGURED",
    "EMAIL_SCOPE_FORBIDDEN",
    "FORBIDDEN",
    "FEATURE_DISABLED",
    "INVALID_PARAM",
    "ACCOUNT_ACCESS_FORBIDDEN",
    "ACCOUNT_NOT_FOUND",
}


def _text(value: Any) -> str:
    return str(value or "").strip()


def _truthy(value: Any) -> bool:
    return _text(value).lower() in {"1", "true", "yes", "on", "y"}


def _split_names(value: Any) -> list[str]:
    if isinstance(value, (list, tuple, set)):
        raw_items = [str(item or "") for item in value]
    else:
        raw_items = re.split(r"[,，\n\r]+", str(value or ""))
    result: list[str] = []
    seen: set[str] = set()
    for item in raw_items:
        name = item.strip()
        key = name.lower()
        if name and key not in seen:
            seen.add(key)
            result.append(name)
    return result


def _normalize_base_url(value: str) -> str:
    raw = _text(value)
    if not raw:
        raise RuntimeError("outlookEmailPlus 未配置服务地址")
    if "://" not in raw:
        raw = f"https://{raw.lstrip('/')}"
    parsed = urlparse(raw)
    if not parsed.scheme or not parsed.netloc:
        raise ValueError(f"outlookEmailPlus 服务地址无效: {value!r}")
    return raw.rstrip("/")


def _bounded_int(value: Any, *, default: int, minimum: int, maximum: int) -> int:
    try:
        number = int(value)
    except (TypeError, ValueError):
        number = default
    return min(max(number, minimum), maximum)


def _normalize_folder(value: Any) -> str:
    folder = _text(value).lower() or "inbox"
    return folder if folder in ALLOWED_FOLDERS else "inbox"


def _strip_markup(text: str) -> str:
    cleaned = html.unescape(str(text or ""))
    cleaned = re.sub(r"<style[^>]*>.*?</style>", " ", cleaned, flags=re.DOTALL | re.IGNORECASE)
    cleaned = re.sub(r"<script[^>]*>.*?</script>", " ", cleaned, flags=re.DOTALL | re.IGNORECASE)
    cleaned = re.sub(r"<[^>]+>", " ", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def _clean_dict(data: dict[str, Any]) -> dict[str, Any]:
    return {key: value for key, value in data.items() if value not in (None, "")}


def _truncate(value: Any, limit: int) -> str:
    text = _text(value)
    if len(text) <= limit:
        return text
    return text[: max(0, limit - 1)]


def _extract_code_length(pattern: str | None) -> str:
    raw = _text(pattern)
    if not raw:
        return ""
    match = re.search(r"\\d\{(\d+)\}", raw)
    return match.group(1) if match else ""


class OutlookEmailApiError(RuntimeError):
    def __init__(self, message: str, *, code: str = "", status_code: int = 0, data: Any = None):
        super().__init__(message)
        self.code = _text(code).upper()
        self.status_code = int(status_code or 0)
        self.data = data


class OutlookEmailMailbox(BaseMailbox):
    """通过 outlookEmailPlus external API 领取 Outlook/Hotmail 邮箱并读取验证码。"""

    def __init__(
        self,
        *,
        api_url: str,
        api_key: str,
        admin_password: str = "",
        fixed_email: str = "",
        provider: str = "outlook",
        project_key: str = "",
        email_domain: str = "",
        caller_id: str = "",
        task_prefix: str = "",
        group_id: str = "",
        account_limit: str | int = "",
        account_offset: str | int = "",
        account_sort_by: str = "",
        account_sort_order: str = "",
        account_tag_ids: str = "",
        account_include_untagged: str | bool = "",
        email_folder: str = "",
        email_top: str | int = "",
        email_subject_contains: str = "",
        email_from_contains: str = "",
        email_keyword: str = "",
        poll_interval: str | int = "",
        skip_tag_names: str | list[str] = "",
        register_success_tag_names: str | list[str] = "",
        plus_success_tag_names: str | list[str] = "",
        proxy: str | None = None,
    ):
        self.api = _normalize_base_url(api_url)
        self.api_key = _text(api_key)
        self.admin_password = _text(admin_password)
        self.fixed_email = _text(fixed_email)
        self.provider = _text(provider).lower() or "outlook"
        self.project_key = _text(project_key)
        self.email_domain = _text(email_domain).lower()
        self.caller_id = _truncate(caller_id or "frciblyk12", 64) or "frciblyk12"
        self.task_prefix = _truncate(task_prefix or "frciblyk12", 80) or "frciblyk12"
        self.group_id = _text(group_id)
        self.account_limit = _bounded_int(account_limit, default=100, minimum=1, maximum=10000)
        self.account_offset = _bounded_int(account_offset, default=0, minimum=0, maximum=1000000)
        self.account_sort_by = _text(account_sort_by)
        self.account_sort_order = _text(account_sort_order).lower()
        self.account_tag_ids = _text(account_tag_ids)
        self.account_include_untagged = _truthy(account_include_untagged)
        self.email_folder = _normalize_folder(email_folder)
        self.email_top = _bounded_int(email_top, default=10, minimum=1, maximum=50)
        self.email_subject_contains = _text(email_subject_contains)
        self.email_from_contains = _text(email_from_contains)
        self.email_keyword = _text(email_keyword)
        self.poll_interval = _bounded_int(poll_interval, default=4, minimum=1, maximum=30)
        self.skip_tag_names = _split_names(skip_tag_names)
        self.register_success_tag_names = _split_names(register_success_tag_names)
        self.plus_success_tag_names = _split_names(plus_success_tag_names)
        self.proxy = {"http": proxy, "https": proxy} if proxy else None
        self._session: requests.Session | None = None
        self._admin_session: requests.Session | None = None
        self._csrf_token: str = ""
        self._claim_lock = threading.Lock()
        self._claims_by_email: dict[str, dict[str, Any]] = {}
        self._completed_claim_tokens: set[str] = set()

        self._assert_ready()

    @classmethod
    def from_config(cls, config: dict) -> "OutlookEmailMailbox":
        return cls(
            api_url=config.get("outlook_email_api_url", ""),
            api_key=config.get("outlook_email_api_key", ""),
            admin_password=config.get("outlook_email_admin_password", ""),
            fixed_email=config.get("outlook_email_fixed_email", ""),
            provider=config.get("outlook_email_provider", ""),
            project_key=config.get("outlook_email_project_key", ""),
            email_domain=config.get("outlook_email_email_domain", ""),
            caller_id=config.get("outlook_email_caller_id", ""),
            task_prefix=config.get("outlook_email_task_prefix", ""),
            group_id=config.get("outlook_email_group_id", ""),
            account_limit=config.get("outlook_email_account_limit", ""),
            account_offset=config.get("outlook_email_account_offset", ""),
            account_sort_by=config.get("outlook_email_account_sort_by", ""),
            account_sort_order=config.get("outlook_email_account_sort_order", ""),
            account_tag_ids=config.get("outlook_email_account_tag_ids", ""),
            account_include_untagged=config.get("outlook_email_account_include_untagged", ""),
            email_folder=config.get("outlook_email_folder", ""),
            email_top=config.get("outlook_email_top", ""),
            email_subject_contains=config.get("outlook_email_subject_contains", ""),
            email_from_contains=config.get("outlook_email_from_contains", ""),
            email_keyword=config.get("outlook_email_keyword", ""),
            poll_interval=config.get("outlook_email_poll_interval", ""),
            skip_tag_names=config.get("outlook_email_skip_tag_names", ""),
            register_success_tag_names=config.get("outlook_email_register_success_tag_names", ""),
            plus_success_tag_names=config.get("outlook_email_plus_success_tag_names", ""),
            proxy=config.get("proxy") or config.get("mailbox_proxy"),
        )

    def _assert_ready(self) -> None:
        if not self.api_key:
            raise RuntimeError("outlookEmailPlus 未配置 API Key")

    def _get_session(self) -> requests.Session:
        if self._session is None:
            session = requests.Session()
            session.proxies = self.proxy or {}
            mark_session_insecure(session)
            session.headers.update(
                {
                    "X-API-Key": self.api_key,
                    "user-agent": "FrciblyK12/outlookEmailPlus-mailbox",
                    "accept": "application/json",
                }
            )
            self._session = session
        return self._session

    def _request_json(
        self,
        method: str,
        path: str,
        *,
        params: dict[str, Any] | None = None,
        json_body: dict[str, Any] | None = None,
        timeout: int = 15,
    ) -> dict[str, Any]:
        session = self._get_session()
        url = f"{self.api}{path}"
        with suppress_insecure_request_warning():
            response = session.request(
                method.upper(),
                url,
                params=_clean_dict(params or {}),
                json=_clean_dict(json_body or {}) if json_body is not None else None,
                timeout=timeout,
            )

        try:
            payload = response.json()
        except Exception as exc:
            raise RuntimeError(f"outlookEmailPlus 响应不是 JSON: HTTP {response.status_code}") from exc

        if not isinstance(payload, dict):
            if response.status_code >= 400:
                raise OutlookEmailApiError(f"HTTP {response.status_code}", status_code=response.status_code)
            return {"items": payload}

        success = payload.get("success")
        error_obj = payload.get("error") if isinstance(payload.get("error"), dict) else {}
        code = _text(payload.get("code") or error_obj.get("code"))
        message = _text(payload.get("message") or error_obj.get("message") or f"HTTP {response.status_code}")
        data = payload.get("data")

        if response.status_code in {401, 403}:
            raise OutlookEmailApiError(message or "outlookEmailPlus API Key 认证失败", code=code, status_code=response.status_code, data=data)
        if response.status_code >= 400 or success is False:
            raise OutlookEmailApiError(message or "outlookEmailPlus 请求失败", code=code, status_code=response.status_code, data=data)
        if success is True and isinstance(data, dict):
            return data
        return payload

    def _get_json(self, path: str, params: dict[str, Any] | None = None, *, timeout: int = 15) -> dict[str, Any]:
        return self._request_json("GET", path, params=params, timeout=timeout)

    def _post_json(self, path: str, body: dict[str, Any], *, timeout: int = 15) -> dict[str, Any]:
        return self._request_json("POST", path, json_body=body, timeout=timeout)

    def peek_email(self) -> str:
        """测试连接用：只探活 external API，不领取邮箱，避免测试按钮消耗租约。"""
        payload = self._get_json("/api/external/health")
        status = _text(payload.get("status") or payload.get("service") or "OK")
        return f"outlookEmailPlus {status}"

    def _new_task_id(self) -> str:
        suffix = uuid.uuid4().hex[:12]
        return _truncate(f"{self.task_prefix}-{suffix}", 128)

    def _claim_random(self) -> dict[str, Any]:
        body = {
            "caller_id": self.caller_id,
            "task_id": self._new_task_id(),
            "provider": self.provider,
            "project_key": self.project_key,
            "email_domain": self.email_domain,
        }
        payload = self._post_json("/api/external/pool/claim-random", body)
        email = _text(payload.get("email"))
        claim_token = _text(payload.get("claim_token"))
        if not email or not claim_token:
            raise RuntimeError("outlookEmailPlus claim-random 未返回 email/claim_token")
        return {
            "account_id": payload.get("account_id"),
            "email": email,
            "email_domain": _text(payload.get("email_domain")),
            "claim_token": claim_token,
            "claimed_at": _text(payload.get("claimed_at")),
            "lease_expires_at": _text(payload.get("lease_expires_at")),
            "caller_id": body["caller_id"],
            "task_id": body["task_id"],
            "provider": self.provider,
            "project_key": self.project_key,
        }

    def _remember_claim(self, claim: dict[str, Any]) -> None:
        email = _text(claim.get("email")).lower()
        if not email:
            return
        with self._claim_lock:
            self._claims_by_email[email] = dict(claim)

    def _mark_claim_done(self, claim: dict[str, Any]) -> None:
        token = _text(claim.get("claim_token"))
        email = _text(claim.get("email")).lower()
        with self._claim_lock:
            if token:
                self._completed_claim_tokens.add(token)
            if email and self._claims_by_email.get(email, {}).get("claim_token") == token:
                self._claims_by_email.pop(email, None)

    def _active_claim_fallback(self) -> dict[str, Any] | None:
        with self._claim_lock:
            if len(self._claims_by_email) == 1:
                return dict(next(iter(self._claims_by_email.values())))
        return None

    @staticmethod
    def _claim_from_account(account: MailboxAccount | None) -> dict[str, Any] | None:
        if account is None:
            return None
        extra = dict(getattr(account, "extra", {}) or {})
        provider_resource = dict(extra.get("provider_resource") or {})
        metadata = dict(provider_resource.get("metadata") or {})
        claim = metadata.get("claim")
        if isinstance(claim, dict) and claim.get("claim_token"):
            result = dict(claim)
            result.setdefault("email", getattr(account, "email", ""))
            result.setdefault("account_id", getattr(account, "account_id", ""))
            return result
        direct = extra.get("claim")
        if isinstance(direct, dict) and direct.get("claim_token"):
            result = dict(direct)
            result.setdefault("email", getattr(account, "email", ""))
            result.setdefault("account_id", getattr(account, "account_id", ""))
            return result
        return None

    def _resolve_claim(self, account: MailboxAccount | None) -> dict[str, Any] | None:
        claim = self._claim_from_account(account)
        if claim:
            return claim
        email = _text(getattr(account, "email", "")).lower() if account else ""
        if email:
            with self._claim_lock:
                if email in self._claims_by_email:
                    return dict(self._claims_by_email[email])
        return self._active_claim_fallback() if account is None else None

    def _build_account(self, *, email: str, account_id: str = "", source: str, claim: dict[str, Any] | None = None) -> MailboxAccount:
        metadata: dict[str, Any] = {
            "email": email,
            "api_url": self.api,
            "source": source,
            "provider": self.provider,
        }
        if claim:
            metadata["claim"] = dict(claim)
            for key in ("email_domain", "claimed_at", "lease_expires_at", "project_key"):
                value = claim.get(key)
                if value not in (None, ""):
                    metadata[key] = value

        resource_id = _text(account_id) or email
        return MailboxAccount(
            email=email,
            account_id=resource_id,
            extra={
                "provider_account": {
                    "provider_type": "mailbox",
                    "provider_name": "outlook_email",
                    "login_identifier": email,
                    "display_name": email,
                    "credentials": {},
                    "metadata": metadata,
                },
                "provider_resource": {
                    "provider_type": "mailbox",
                    "provider_name": "outlook_email",
                    "resource_type": "mailbox",
                    "resource_identifier": resource_id,
                    "handle": email,
                    "display_name": email,
                    "metadata": metadata,
                },
            },
        )

    def get_email(self) -> MailboxAccount:
        if self.fixed_email:
            return self._build_account(email=self.fixed_email, account_id=self.fixed_email, source="fixed")

        claim = self._claim_random()
        self._remember_claim(claim)
        return self._build_account(
            email=_text(claim.get("email")),
            account_id=_text(claim.get("account_id")),
            source="claim-random",
            claim=claim,
        )

    def _mail_scope_params(self, account: MailboxAccount, *, timeout: int = 120, keyword: str = "") -> dict[str, Any]:
        claim = self._resolve_claim(account)
        params: dict[str, Any] = {
            "folder": self.email_folder,
            "top": self.email_top,
        }
        if claim and claim.get("claim_token"):
            params["claim_token"] = claim["claim_token"]
        else:
            params["email"] = account.email

        if self.email_from_contains:
            params["from_contains"] = self.email_from_contains
        subject_contains = self.email_subject_contains or self.email_keyword or _text(keyword)
        if subject_contains:
            params["subject_contains"] = subject_contains
        if timeout:
            params["since_minutes"] = max(10, int(math.ceil(max(1, int(timeout)) / 60)) + 1)
        return params

    def _list_messages(self, account: MailboxAccount, runtime_keyword: str = "", *, timeout: int = 120) -> list[dict[str, Any]]:
        payload = self._get_json("/api/external/messages", self._mail_scope_params(account, timeout=timeout, keyword=runtime_keyword))
        items = payload.get("emails")
        if not isinstance(items, list):
            items = payload.get("items") if isinstance(payload.get("items"), list) else []
        return [item for item in items if isinstance(item, dict)]

    @staticmethod
    def _message_id(mail: dict[str, Any]) -> str:
        explicit = _text(mail.get("id") or mail.get("message_id") or mail.get("internet_message_id"))
        if explicit:
            return explicit
        return "|".join(
            _text(mail.get(key))
            for key in ("folder", "date", "created_at", "from_address", "subject", "content_preview")
            if _text(mail.get(key))
        )

    @staticmethod
    def _message_text(mail: dict[str, Any]) -> str:
        fields = (
            "subject",
            "body_preview",
            "preview",
            "summary",
            "text",
            "content",
            "content_preview",
            "html_content",
            "raw_content",
            "body",
            "html",
            "from",
            "from_address",
        )
        return _strip_markup(" ".join(_text(mail.get(field)) for field in fields))

    def get_current_ids(self, account: MailboxAccount) -> set:
        claim = self._resolve_claim(account)
        if claim and claim.get("claim_token"):
            return set()
        return {self._message_id(mail) for mail in self._list_messages(account) if self._message_id(mail)}

    def _verification_params(
        self,
        account: MailboxAccount,
        *,
        keyword: str = "",
        timeout: int = 120,
        code_pattern: str | None = None,
    ) -> dict[str, Any]:
        params = self._mail_scope_params(account, timeout=timeout, keyword=keyword)
        if code_pattern:
            params["code_regex"] = code_pattern
            code_length = _extract_code_length(code_pattern)
            if code_length:
                params["code_length"] = code_length
        return params

    def _wait_remote_verification(
        self,
        *,
        path: str,
        result_key: str,
        account: MailboxAccount,
        keyword: str = "",
        timeout: int = 120,
        code_pattern: str | None = None,
    ) -> str:
        started = time.time()
        last_error: Exception | None = None
        params = self._verification_params(account, keyword=keyword, timeout=timeout, code_pattern=code_pattern)

        while time.time() - started < timeout:
            try:
                payload = self._get_json(path, params, timeout=max(15, min(60, int(timeout))))
                value = _text(payload.get(result_key) or payload.get("code") or payload.get("link"))
                if value:
                    return value
                last_error = RuntimeError(f"outlookEmailPlus 未返回 {result_key}")
            except OutlookEmailApiError as exc:
                last_error = exc
                if exc.code in FATAL_CODES:
                    raise RuntimeError(f"outlookEmailPlus 请求失败: {exc}") from exc
                if exc.code not in TRANSIENT_CODES:
                    raise RuntimeError(f"outlookEmailPlus 请求失败: {exc}") from exc
            time.sleep(self.poll_interval)

        label = "验证码" if result_key == "verification_code" else "验证链接"
        message = f"等待{label}超时 ({timeout}s)"
        if last_error:
            message += f"，最后一次错误: {last_error}"
        raise TimeoutError(message)

    def _matches_keyword(self, mail: dict[str, Any], runtime_keyword: str = "") -> bool:
        text = self._message_text(mail).lower()
        for keyword in (self.email_keyword, _text(runtime_keyword)):
            if keyword and keyword.lower() not in text:
                return False
        return True

    def _wait_local_code(
        self,
        account: MailboxAccount,
        *,
        keyword: str = "",
        timeout: int = 120,
        before_ids: set | None = None,
        code_pattern: str | None = None,
    ) -> str:
        seen = set(before_ids or [])
        pattern = re.compile(code_pattern or DEFAULT_CODE_PATTERN)
        started = time.time()
        last_error: Exception | None = None
        while time.time() - started < timeout:
            try:
                for mail in self._list_messages(account, runtime_keyword=keyword, timeout=timeout):
                    mid = self._message_id(mail)
                    if mid and mid in seen:
                        continue
                    if not self._matches_keyword(mail, keyword):
                        continue
                    text = re.sub(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", " ", self._message_text(mail))
                    match = pattern.search(text)
                    if match:
                        if mid:
                            seen.add(mid)
                        return match.group(1) if match.groups() else match.group(0)
            except Exception as exc:  # noqa: BLE001
                last_error = exc
            time.sleep(self.poll_interval)
        message = f"等待验证码超时 ({timeout}s)"
        if last_error:
            message += f"，最后一次错误: {last_error}"
        raise TimeoutError(message)

    def _wait_local_link(
        self,
        account: MailboxAccount,
        *,
        keyword: str = "",
        timeout: int = 120,
        before_ids: set | None = None,
    ) -> str:
        seen = set(before_ids or [])
        started = time.time()
        last_error: Exception | None = None
        while time.time() - started < timeout:
            try:
                for mail in self._list_messages(account, runtime_keyword=keyword, timeout=timeout):
                    mid = self._message_id(mail)
                    if not mid or mid in seen:
                        continue
                    seen.add(mid)
                    link = _extract_verification_link(self._message_text(mail), keyword)
                    if link:
                        return link
            except Exception as exc:  # noqa: BLE001
                last_error = exc
            time.sleep(self.poll_interval)
        message = f"等待验证链接超时 ({timeout}s)"
        if last_error:
            message += f"，最后一次错误: {last_error}"
        raise TimeoutError(message)

    def wait_for_code(
        self,
        account: MailboxAccount,
        keyword: str = "",
        timeout: int = 120,
        before_ids: set = None,
        code_pattern: str = None,
    ) -> str:
        return self._wait_local_code(
            account,
            keyword=keyword,
            timeout=timeout,
            before_ids=before_ids,
            code_pattern=code_pattern,
        )

    def wait_for_link(
        self,
        account: MailboxAccount,
        keyword: str = "",
        timeout: int = 120,
        before_ids: set = None,
    ) -> str:
        claim = self._resolve_claim(account)
        if claim and claim.get("claim_token"):
            return self._wait_remote_verification(
                path="/api/external/verification-link",
                result_key="verification_link",
                account=account,
                keyword=keyword,
                timeout=timeout,
            )
        return self._wait_local_link(account, keyword=keyword, timeout=timeout, before_ids=before_ids)

    @staticmethod
    def _claim_body(claim: dict[str, Any], *, result: str | None = None, detail: str | None = None, reason: str | None = None) -> dict[str, Any]:
        body: dict[str, Any] = {
            "account_id": claim.get("account_id"),
            "claim_token": claim.get("claim_token"),
            "caller_id": claim.get("caller_id"),
            "task_id": claim.get("task_id"),
        }
        if result is not None:
            body["result"] = result
            body["detail"] = _truncate(detail or "", 512)
        if reason is not None:
            body["reason"] = _truncate(reason or "", 256)
        return body

    def _complete_claim(self, claim: dict[str, Any], *, result: str, detail: str = "") -> str:
        token = _text(claim.get("claim_token"))
        if not token or token in self._completed_claim_tokens:
            return ""
        try:
            payload = self._post_json(
                "/api/external/pool/claim-complete",
                self._claim_body(claim, result=result, detail=detail),
            )
            self._mark_claim_done(claim)
            status = _text(payload.get("pool_status")) or "completed"
            return f"claim-complete({result}): {status}"
        except OutlookEmailApiError as exc:
            if exc.code == "NOT_CLAIMED":
                self._mark_claim_done(claim)
                return "claim 已结束，跳过重复回传"
            raise

    def _release_claim(self, claim: dict[str, Any], *, reason: str = "") -> str:
        token = _text(claim.get("claim_token"))
        if not token or token in self._completed_claim_tokens:
            return ""
        try:
            payload = self._post_json(
                "/api/external/pool/claim-release",
                self._claim_body(claim, reason=reason),
            )
            self._mark_claim_done(claim)
            status = _text(payload.get("pool_status")) or "available"
            return f"claim-release: {status}"
        except OutlookEmailApiError as exc:
            if exc.code == "NOT_CLAIMED":
                self._mark_claim_done(claim)
                return "claim 已结束，跳过释放"
            raise

    @staticmethod
    def _failure_result(reason: str) -> str:
        text = str(reason or "").lower()
        if any(token in text for token in ("验证码", "verification_code", "verification code", "verification_timeout", "验证链接", "verification_link", "mail_not_found", "email_not_found")):
            return "verification_timeout"
        if any(token in text for token in ("风控", "blocked", "provider_blocked", "rate limit", "too many requests", "429")):
            return "provider_blocked"
        if any(token in text for token in ("credential_invalid", "invalid credential", "凭据", "授权失效")):
            return "credential_invalid"
        if any(token in text for token in ("proxy", "network", "connection", "temporary failure", "dns", "网络", "连接")):
            return "network_error"
        return ""

    def mark_failure(self, account: MailboxAccount | None = None, *, reason: str = "") -> list[str]:
        claim = self._resolve_claim(account)
        if not claim or not claim.get("claim_token"):
            return []
        result = self._failure_result(reason)
        if result:
            return [self._complete_claim(claim, result=result, detail=reason)]
        return [self._release_claim(claim, reason=reason or "registration failed")]

    def release_account(self, account: MailboxAccount | None = None, *, reason: str = "") -> list[str]:
        claim = self._resolve_claim(account)
        if not claim or not claim.get("claim_token"):
            return []
        return [self._release_claim(claim, reason=reason or "released by FrciblyK12")]

    def _get_admin_session(self) -> requests.Session:
        if self._admin_session is not None:
            return self._admin_session
        if not self.admin_password:
            raise RuntimeError("outlookEmailPlus 未配置管理员密码，无法执行打标签")

        session = requests.Session()
        session.proxies = self.proxy or {}
        mark_session_insecure(session)
        session.headers.update(
            {
                "user-agent": "FrciblyK12/outlookEmailPlus-mailbox",
                "accept": "application/json",
            }
        )
        with suppress_insecure_request_warning():
            login_response = session.post(
                f"{self.api}/login",
                json={"password": self.admin_password},
                timeout=15,
            )
        login_payload = self._response_json(login_response, "outlookEmailPlus 登录")
        if login_response.status_code >= 400 or login_payload.get("success") is False:
            message = login_payload.get("error") or login_payload.get("message") or f"HTTP {login_response.status_code}"
            raise RuntimeError(f"outlookEmailPlus 管理端登录失败: {message}")

        with suppress_insecure_request_warning():
            csrf_response = session.get(f"{self.api}/api/csrf-token", timeout=15)
        csrf_payload = self._response_json(csrf_response, "outlookEmailPlus CSRF")
        self._csrf_token = _text(csrf_payload.get("csrf_token"))
        if self._csrf_token:
            session.headers.update({"X-CSRFToken": self._csrf_token})
        self._admin_session = session
        return session

    @staticmethod
    def _response_json(response, label: str) -> dict[str, Any]:
        try:
            payload = response.json()
        except Exception as exc:
            raise RuntimeError(f"{label} 响应不是 JSON: HTTP {response.status_code}") from exc
        return payload if isinstance(payload, dict) else {"items": payload}

    def _admin_get_json(self, path: str) -> dict[str, Any]:
        session = self._get_admin_session()
        with suppress_insecure_request_warning():
            response = session.get(f"{self.api}{path}", timeout=15)
        payload = self._response_json(response, f"outlookEmailPlus GET {path}")
        if response.status_code >= 400 or payload.get("success") is False:
            message = payload.get("error") or payload.get("message") or f"HTTP {response.status_code}"
            raise RuntimeError(f"outlookEmailPlus 管理端请求失败: {message}")
        return payload

    def _admin_post_json(self, path: str, body: dict[str, Any]) -> dict[str, Any]:
        session = self._get_admin_session()
        with suppress_insecure_request_warning():
            response = session.post(f"{self.api}{path}", json=body, timeout=15)
        payload = self._response_json(response, f"outlookEmailPlus POST {path}")
        if response.status_code >= 400 or payload.get("success") is False:
            message = payload.get("error") or payload.get("message") or f"HTTP {response.status_code}"
            raise RuntimeError(f"outlookEmailPlus 管理端请求失败: {message}")
        return payload

    def _list_tags(self) -> list[dict[str, Any]]:
        payload = self._admin_get_json("/api/tags")
        tags = payload.get("tags")
        return [item for item in tags if isinstance(item, dict)] if isinstance(tags, list) else []

    def _get_or_create_tag_id(self, name: str) -> int:
        normalized = name.strip().lower()
        for tag in self._list_tags():
            if _text(tag.get("name")).lower() == normalized:
                return int(tag.get("id") or 0)
        payload = self._admin_post_json("/api/tags", {"name": name, "color": "#1a1a1a"})
        tag = payload.get("tag") if isinstance(payload.get("tag"), dict) else {}
        tag_id = int(tag.get("id") or 0)
        if tag_id <= 0:
            raise RuntimeError(f"outlookEmailPlus 创建标签后未返回有效 ID: {name}")
        return tag_id

    def _resolve_account_id(self, *, email: str, account_id: str = "") -> int:
        try:
            return int(str(account_id or "").strip())
        except (TypeError, ValueError):
            return 0

    def add_tags_to_account(self, *, email: str, account_id: str = "", tag_names: list[str] | None = None) -> list[str]:
        names = _split_names(tag_names or [])
        if not names:
            return []
        resolved_account_id = self._resolve_account_id(email=email, account_id=account_id)
        if resolved_account_id <= 0:
            raise RuntimeError(f"outlookEmailPlus 未找到可打标签的账号 ID: {email}")

        applied: list[str] = []
        for name in names:
            tag_id = self._get_or_create_tag_id(name)
            if tag_id <= 0:
                continue
            self._admin_post_json(
                "/api/accounts/tags",
                {"account_ids": [resolved_account_id], "tag_id": tag_id, "action": "add"},
            )
            applied.append(f"tag:{name}")
        return applied

    def _mark_success(self, account: MailboxAccount, *, tag_names: list[str]) -> list[str]:
        messages: list[str] = []
        claim = self._resolve_claim(account)
        if claim and claim.get("claim_token"):
            message = self._complete_claim(claim, result="success", detail="registration success")
            if message:
                messages.append(message)
        if tag_names:
            messages.extend(
                self.add_tags_to_account(
                    email=account.email,
                    account_id=account.account_id,
                    tag_names=tag_names,
                )
            )
        return [item for item in messages if item]

    def mark_registration_success(self, account: MailboxAccount) -> list[str]:
        return self._mark_success(account, tag_names=self.register_success_tag_names)

    def mark_plus_success(self, account: MailboxAccount) -> list[str]:
        return self._mark_success(account, tag_names=self.plus_success_tag_names)
