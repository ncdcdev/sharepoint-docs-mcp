"""Tests for the verifier of tokens passed directly in OAuth mode (src/direct_token_verifier.py)"""

import asyncio

import httpx
import pytest

from src.direct_token_verifier import SharePointDirectTokenVerifier

BASE_URL = "https://test.sharepoint.com"
REQUIRED_SCOPES = ["https://test.sharepoint.com/.default", "offline_access"]
TOKEN = "token-from-azure-ad"


def _create_verifier(
    respond, requests: list[httpx.Request]
) -> SharePointDirectTokenVerifier:
    """Create the verifier with SharePoint replaced by respond; requests collects what SharePoint received"""

    def handler(request: httpx.Request) -> httpx.Response:
        requests.append(request)
        return respond(request)

    return SharePointDirectTokenVerifier(
        base_url=BASE_URL,
        required_scopes=REQUIRED_SCOPES,
        transport=httpx.MockTransport(handler),
    )


class TestSharePointDirectTokenVerifier:
    """SharePointDirectTokenVerifier asks SharePoint whether it accepts the token"""

    @pytest.mark.unit
    @pytest.mark.parametrize("status_code", [200, 403])
    def test_accepts_token_that_sharepoint_accepts(self, status_code):
        """Test that the token is accepted when SharePoint answers 2xx, or 403 for a user who can't open the root site"""
        requests: list[httpx.Request] = []
        verifier = _create_verifier(lambda _: httpx.Response(status_code), requests)

        access_token = asyncio.run(verifier.verify_token(TOKEN))

        assert access_token is not None
        assert access_token.token == TOKEN
        # FastMCP rejects requests whose token lacks the required scopes
        assert set(REQUIRED_SCOPES) <= set(access_token.scopes)
        assert len(requests) == 1
        assert str(requests[0].url) == f"{BASE_URL}/_api/web?$select=Id"
        assert requests[0].headers["Authorization"] == f"Bearer {TOKEN}"

    @pytest.mark.unit
    def test_rejects_token_that_sharepoint_rejects(self):
        """Test that the token is rejected when SharePoint answers 401"""
        verifier = _create_verifier(lambda _: httpx.Response(401), [])

        assert asyncio.run(verifier.verify_token(TOKEN)) is None

    @pytest.mark.unit
    @pytest.mark.parametrize("status_code", [404, 429, 500, 503])
    def test_rejects_token_when_sharepoint_gives_no_answer_about_it(
        self, status_code
    ):
        """Test that the token is rejected when SharePoint answers neither 2xx, 401 nor 403"""
        verifier = _create_verifier(lambda _: httpx.Response(status_code), [])

        assert asyncio.run(verifier.verify_token(TOKEN)) is None

    @pytest.mark.unit
    def test_rejects_token_when_sharepoint_is_unreachable(self):
        """Test that the token is rejected when the request to SharePoint fails"""

        def fail(request: httpx.Request) -> httpx.Response:
            raise httpx.ConnectTimeout("timed out", request=request)

        verifier = _create_verifier(fail, [])

        assert asyncio.run(verifier.verify_token(TOKEN)) is None

    @pytest.mark.unit
    def test_rejects_empty_token_without_asking_sharepoint(self):
        """Test that an empty token is rejected without a request to SharePoint"""
        requests: list[httpx.Request] = []
        verifier = _create_verifier(lambda _: httpx.Response(200), requests)

        assert asyncio.run(verifier.verify_token("")) is None
        assert requests == []

    @pytest.mark.unit
    def test_reuses_result_for_accepted_token(self):
        """Test that SharePoint is asked once for a token it accepted, not on every MCP request"""
        requests: list[httpx.Request] = []
        verifier = _create_verifier(lambda _: httpx.Response(200), requests)

        async def verify_twice():
            await verifier.verify_token(TOKEN)
            return await verifier.verify_token(TOKEN)

        assert asyncio.run(verify_twice()) is not None
        assert len(requests) == 1

    @pytest.mark.unit
    def test_asks_again_after_rejecting_token(self):
        """Test that a rejection is not reused, because a failure to reach SharePoint may be temporary"""
        answers = iter([httpx.Response(503), httpx.Response(200)])
        requests: list[httpx.Request] = []
        verifier = _create_verifier(lambda _: next(answers), requests)

        async def verify_twice():
            first = await verifier.verify_token(TOKEN)
            second = await verifier.verify_token(TOKEN)
            return first, second

        first, second = asyncio.run(verify_twice())

        assert first is None
        assert second is not None
        assert len(requests) == 2
