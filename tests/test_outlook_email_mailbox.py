"""outlookEmailPlus mailbox provider tests."""
from __future__ import annotations

import json

from core.base_mailbox import create_mailbox
from core.outlook_email_mailbox import OutlookEmailMailbox
from infrastructure.provider_definitions_repository import ProviderDefinitionsRepository


class FakeResponse:
    def __init__(self, payload, *, status_code: int = 200):
        self.payload = payload
        self.status_code = status_code

    def json(self):
        return self.payload


class FakeSession:
    def __init__(self, responses):
        self.responses = list(responses)
        self.headers = {}
        self.proxies = {}
        self.verify = True
        self.calls = []

    def request(self, method, url, **kwargs):
        self.calls.append({"method": method.upper(), "url": url, "kwargs": kwargs, "headers": dict(self.headers)})
        if not self.responses:
            raise AssertionError(f"unexpected request: {method} {url}")
        return self.responses.pop(0)

    def get(self, url, **kwargs):
        return self.request("GET", url, **kwargs)

    def post(self, url, **kwargs):
        return self.request("POST", url, **kwargs)


def test_outlook_email_fixed_email_does_not_expose_provider_secrets():
    mailbox = OutlookEmailMailbox(
        api_url="mail.example.test",
        api_key="fake-api-key",
        admin_password="fake-admin-password",
        fixed_email="fixed@outlook.com",
    )

    account = mailbox.get_email()

    serialized_extra = json.dumps(account.extra, ensure_ascii=False)
    assert mailbox.api == "https://mail.example.test"
    assert account.email == "fixed@outlook.com"
    assert account.account_id == "fixed@outlook.com"
    assert account.extra["provider_account"]["credentials"] == {}
    assert "fake-api-key" not in serialized_extra
    assert "fake-admin-password" not in serialized_extra
    assert "claim_token" not in serialized_extra


def test_outlook_email_claims_random_account_from_external_pool(monkeypatch):
    session = FakeSession(
        [
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "account_id": 2,
                        "email": "ok@hotmail.com",
                        "email_domain": "hotmail.com",
                        "claim_token": "clm_xxx",
                        "claimed_at": "2026-07-05T08:00:00Z",
                        "lease_expires_at": "2026-07-05T08:10:00Z",
                    },
                }
            )
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)

    mailbox = OutlookEmailMailbox(
        api_url="https://mail.example.test",
        api_key="fake-api-key",
        provider="outlook",
        project_key="project-A",
        email_domain="hotmail.com",
        caller_id="frciblyk12-test",
        task_prefix="task-prefix",
    )

    account = mailbox.get_email()

    assert account.email == "ok@hotmail.com"
    assert account.account_id == "2"
    assert session.calls[0]["method"] == "POST"
    assert session.calls[0]["url"] == "https://mail.example.test/api/external/pool/claim-random"
    assert session.calls[0]["headers"]["X-API-Key"] == "fake-api-key"
    body = session.calls[0]["kwargs"]["json"]
    assert body["caller_id"] == "frciblyk12-test"
    assert body["task_id"].startswith("task-prefix-")
    assert body["provider"] == "outlook"
    assert body["project_key"] == "project-A"
    assert body["email_domain"] == "hotmail.com"
    claim = account.extra["provider_resource"]["metadata"]["claim"]
    assert claim["claim_token"] == "clm_xxx"
    assert mailbox.get_current_ids(account) == set()


def test_outlook_email_wait_for_code_uses_verification_code_api(monkeypatch):
    session = FakeSession(
        [
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "account_id": 2,
                        "email": "ok@hotmail.com",
                        "claim_token": "clm_xxx",
                        "lease_expires_at": "2026-07-05T08:10:00Z",
                    },
                }
            ),
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "verification_code": "123456",
                        "matched_email_id": "msg-1",
                        "method": "graph",
                    },
                }
            ),
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)

    mailbox = OutlookEmailMailbox(
        api_url="https://mail.example.test",
        api_key="fake-api-key",
        email_folder="junkemail",
        email_subject_contains="OpenAI",
        poll_interval="1",
    )
    account = mailbox.get_email()

    code = mailbox.wait_for_code(account, keyword="ignored", code_pattern=r"(\d{6})", timeout=5)

    assert code == "123456"
    assert session.calls[1]["method"] == "GET"
    assert session.calls[1]["url"] == "https://mail.example.test/api/external/verification-code"
    assert session.calls[1]["kwargs"]["params"] == {
        "folder": "junkemail",
        "top": 10,
        "claim_token": "clm_xxx",
        "subject_contains": "OpenAI",
        "since_minutes": 10,
        "code_regex": r"(\d{6})",
        "code_length": "6",
    }


def test_outlook_email_wait_for_code_retries_not_found(monkeypatch):
    session = FakeSession(
        [
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "account_id": 2,
                        "email": "ok@hotmail.com",
                        "claim_token": "clm_xxx",
                        "lease_expires_at": "2026-07-05T08:10:00Z",
                    },
                }
            ),
            FakeResponse({"success": False, "code": "VERIFICATION_CODE_NOT_FOUND", "message": "not found", "data": None}, status_code=404),
            FakeResponse({"success": True, "code": "OK", "data": {"verification_code": "654321"}}),
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)
    monkeypatch.setattr("time.sleep", lambda _seconds: None)

    mailbox = OutlookEmailMailbox(api_url="https://mail.example.test", api_key="fake-api-key", poll_interval="1")
    account = mailbox.get_email()

    assert mailbox.wait_for_code(account, timeout=5) == "654321"
    assert session.calls[1]["url"].endswith("/api/external/verification-code")
    assert session.calls[2]["url"].endswith("/api/external/verification-code")


def test_outlook_email_wait_for_link_uses_verification_link_api(monkeypatch):
    session = FakeSession(
        [
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "account_id": 2,
                        "email": "ok@hotmail.com",
                        "claim_token": "clm_xxx",
                        "lease_expires_at": "2026-07-05T08:10:00Z",
                    },
                }
            ),
            FakeResponse({"success": True, "code": "OK", "data": {"verification_link": "https://auth.example/verify"}}),
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)

    mailbox = OutlookEmailMailbox(api_url="https://mail.example.test", api_key="fake-api-key")
    account = mailbox.get_email()

    assert mailbox.wait_for_link(account, timeout=5) == "https://auth.example/verify"
    assert session.calls[1]["url"] == "https://mail.example.test/api/external/verification-link"
    assert session.calls[1]["kwargs"]["params"]["claim_token"] == "clm_xxx"


def test_outlook_email_fixed_email_falls_back_to_messages_api(monkeypatch):
    session = FakeSession(
        [
            FakeResponse({"success": True, "code": "OK", "data": {"emails": [{"id": "old", "subject": "OpenAI", "content_preview": "old 000000"}]}}),
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "emails": [
                            {"id": "old", "subject": "OpenAI", "content_preview": "old 000000"},
                            {"id": "new", "subject": "OpenAI", "content_preview": "Your code is 123456"},
                        ]
                    },
                }
            ),
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)

    mailbox = OutlookEmailMailbox(
        api_url="https://mail.example.test",
        api_key="fake-api-key",
        fixed_email="user@outlook.com",
        email_folder="inbox",
        email_top="10",
    )
    account = mailbox.get_email()
    before_ids = mailbox.get_current_ids(account)

    code = mailbox.wait_for_code(account, keyword="OpenAI", before_ids=before_ids, timeout=1)

    assert before_ids == {"old"}
    assert code == "123456"
    assert session.calls[0]["url"] == "https://mail.example.test/api/external/messages"
    assert session.calls[0]["kwargs"]["params"] == {
        "folder": "inbox",
        "top": 10,
        "email": "user@outlook.com",
        "since_minutes": 10,
    }
    assert session.calls[1]["kwargs"]["params"] == {
        "folder": "inbox",
        "top": 10,
        "email": "user@outlook.com",
        "subject_contains": "OpenAI",
        "since_minutes": 10,
    }


def test_outlook_email_marks_registration_success_with_claim_complete(monkeypatch):
    session = FakeSession(
        [
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "account_id": 2,
                        "email": "ok@hotmail.com",
                        "claim_token": "clm_xxx",
                        "lease_expires_at": "2026-07-05T08:10:00Z",
                    },
                }
            ),
            FakeResponse({"success": True, "code": "OK", "data": {"account_id": 2, "pool_status": "available"}}),
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)

    mailbox = OutlookEmailMailbox(api_url="https://mail.example.test", api_key="fake-api-key")
    account = mailbox.get_email()

    assert mailbox.mark_registration_success(account) == ["claim-complete(success): available"]
    assert session.calls[1]["method"] == "POST"
    assert session.calls[1]["url"] == "https://mail.example.test/api/external/pool/claim-complete"
    assert session.calls[1]["kwargs"]["json"] == {
        "account_id": 2,
        "claim_token": "clm_xxx",
        "caller_id": "frciblyk12",
        "task_id": account.extra["provider_resource"]["metadata"]["claim"]["task_id"],
        "result": "success",
        "detail": "registration success",
    }
    assert mailbox.mark_plus_success(account) == []


def test_outlook_email_marks_verification_timeout_failure(monkeypatch):
    session = FakeSession(
        [
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "account_id": 2,
                        "email": "ok@hotmail.com",
                        "claim_token": "clm_xxx",
                        "lease_expires_at": "2026-07-05T08:10:00Z",
                    },
                }
            ),
            FakeResponse({"success": True, "code": "OK", "data": {"account_id": 2, "pool_status": "cooldown"}}),
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)

    mailbox = OutlookEmailMailbox(api_url="https://mail.example.test", api_key="fake-api-key")
    account = mailbox.get_email()

    assert mailbox.mark_failure(account, reason="等待验证码超时") == ["claim-complete(verification_timeout): cooldown"]
    assert session.calls[1]["url"] == "https://mail.example.test/api/external/pool/claim-complete"
    assert session.calls[1]["kwargs"]["json"]["result"] == "verification_timeout"


def test_outlook_email_releases_generic_failure(monkeypatch):
    session = FakeSession(
        [
            FakeResponse(
                {
                    "success": True,
                    "code": "OK",
                    "data": {
                        "account_id": 2,
                        "email": "ok@hotmail.com",
                        "claim_token": "clm_xxx",
                        "lease_expires_at": "2026-07-05T08:10:00Z",
                    },
                }
            ),
            FakeResponse({"success": True, "code": "OK", "data": {"account_id": 2, "pool_status": "available"}}),
        ]
    )
    monkeypatch.setattr("requests.Session", lambda: session)

    mailbox = OutlookEmailMailbox(api_url="https://mail.example.test", api_key="fake-api-key")
    account = mailbox.get_email()

    assert mailbox.mark_failure(account, reason="表单提交失败") == ["claim-release: available"]
    assert session.calls[1]["url"] == "https://mail.example.test/api/external/pool/claim-release"
    assert session.calls[1]["kwargs"]["json"]["reason"] == "表单提交失败"


def test_outlook_email_provider_definition_and_factory_are_wired():
    ProviderDefinitionsRepository().ensure_seeded()

    definition = ProviderDefinitionsRepository().get_by_key("mailbox", "outlook_email_api")
    mailbox = create_mailbox(
        "outlook_email_api",
        extra={
            "outlook_email_api_url": "https://mail.example.test",
            "outlook_email_api_key": "fake-api-key",
            "outlook_email_fixed_email": "fixed@outlook.com",
            "outlook_email_provider": "outlook",
            "outlook_email_project_key": "project-A",
        },
    )

    assert definition is not None
    assert definition.driver_type == "outlook_email_api"
    assert isinstance(mailbox, OutlookEmailMailbox)
    assert mailbox.provider == "outlook"
    assert mailbox.project_key == "project-A"
    assert mailbox.get_email().email == "fixed@outlook.com"
