"""Tests for OAuth mode token handling (token retrieval and auth provider)"""

import asyncio
import base64
import hashlib
import json
import os
import re
import secrets
from functools import partial
from typing import Any
from unittest.mock import AsyncMock, Mock, patch
from urllib.parse import parse_qs, urlsplit

import fastmcp
import httpx
import pytest
from authlib.integrations.httpx_client import AsyncOAuth2Client
from fastmcp import Context, FastMCP
from fastmcp.server.auth import AccessToken
from fastmcp.server.auth.oidc_proxy import OIDCConfiguration, OIDCProxy
from starlette.testclient import TestClient

from src.config import SharePointConfig
from src.direct_token_verifier import SharePointDirectTokenVerifier
from src.server import _create_auth_provider, _get_token_from_request, register_tools

TENANT_ID = "test-tenant-id"
SERVER_BASE_URL = "http://localhost:8000"
SHAREPOINT_SCOPES = ["https://test.sharepoint.com/.default", "offline_access"]
AZURE_OIDC_CONFIG = OIDCConfiguration(
    strict=False,
    issuer=f"https://login.microsoftonline.com/{TENANT_ID}/v2.0",
    authorization_endpoint=f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/authorize",
    token_endpoint=f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token",
    jwks_uri=f"https://login.microsoftonline.com/{TENANT_ID}/discovery/v2.0/keys",
)
CLIENT_REDIRECT_URI = "http://localhost:1234/callback"
# Stand-ins for the Microsoft tokens for SharePoint that Azure AD issues
MICROSOFT_TOKEN_FROM_SIGN_IN = "microsoft-token-from-sign-in"
DIRECT_MICROSOFT_TOKEN = "direct-microsoft-token"
MICROSOFT_TOKEN_FROM_REFRESH = "microsoft-token-from-refresh"


def create_oauth_config(allow_direct_token: str | None = None) -> SharePointConfig:
    """Create the OAuth mode config

    SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is left unset when allow_direct_token is None.
    """
    env = {
        "SHAREPOINT_AUTH_MODE": "oauth",
        "SHAREPOINT_BASE_URL": "https://test.sharepoint.com",
        "SHAREPOINT_TENANT_ID": TENANT_ID,
        "SHAREPOINT_OAUTH_CLIENT_ID": "test-client-id",
        "SHAREPOINT_OAUTH_CLIENT_SECRET": "test-client-secret",
        "SHAREPOINT_OAUTH_SERVER_BASE_URL": SERVER_BASE_URL,
    }
    if allow_direct_token is not None:
        env["SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN"] = allow_direct_token
    with patch.dict(os.environ, env, clear=True):
        return SharePointConfig()


@pytest.fixture
def sharepoint_token_checks(monkeypatch):
    """Replace SharePoint's answer to the direct token check: it accepts only DIRECT_MICROSOFT_TOKEN

    Returns the tokens that the check sent to SharePoint.
    """
    checked_tokens: list[str] = []

    def answer(request: httpx.Request) -> httpx.Response:
        token = request.headers["Authorization"].removeprefix("Bearer ")
        checked_tokens.append(token)
        return httpx.Response(200 if token == DIRECT_MICROSOFT_TOKEN else 401)

    monkeypatch.setattr(
        "src.server.SharePointDirectTokenVerifier",
        partial(SharePointDirectTokenVerifier, transport=httpx.MockTransport(answer)),
    )
    return checked_tokens


@pytest.fixture
def create_oauth_provider(tmp_path, monkeypatch, sharepoint_token_checks):
    """Create the OAuth mode auth provider without fetching the Azure AD OIDC config

    The OAuth mode config stays in src.server.config until the test ends,
    because the tools read it when they are called.
    """
    # The OAuth proxy stores registered clients and tokens under FastMCP's home directory
    monkeypatch.setattr(fastmcp.settings, "home", tmp_path)

    def _create(allow_direct_token: str | None = None):
        monkeypatch.setattr("src.server.config", create_oauth_config(allow_direct_token))
        with patch.object(
            OIDCProxy, "get_oidc_configuration", return_value=AZURE_OIDC_CONFIG
        ):
            return _create_auth_provider()

    return _create


@pytest.fixture
def search_client_class(monkeypatch):
    """Replace SharePointSearchClient so that tests can see the token sent to SharePoint"""
    client_class = Mock()
    client_class.return_value.search_documents.return_value = []
    monkeypatch.setattr("src.server.SharePointSearchClient", client_class)
    return client_class


@pytest.fixture
def create_oauth_app(create_oauth_provider, search_client_class, monkeypatch):
    """Create the MCP server's HTTP app in OAuth mode, with the tools registered"""

    def _create(allow_direct_token: str | None = None):
        server = FastMCP("test", auth=create_oauth_provider(allow_direct_token))
        monkeypatch.setattr("src.server.mcp", server)
        register_tools()
        return server.http_app()

    return _create


def _approve_consent(client: TestClient, code_challenge: str) -> tuple[str, str]:
    """Register an MCP client and approve FastMCP's consent page; returns the client ID and the Azure AD authorize URL"""
    registration = client.post(
        "/register",
        json={
            "redirect_uris": [CLIENT_REDIRECT_URI],
            "token_endpoint_auth_method": "none",
        },
    )
    client_id = registration.json()["client_id"]
    authorize = client.get(
        "/authorize",
        params={
            "response_type": "code",
            "client_id": client_id,
            "redirect_uri": CLIENT_REDIRECT_URI,
            "code_challenge": code_challenge,
            "code_challenge_method": "S256",
            "state": "test-state",
            "scope": " ".join(SHAREPOINT_SCOPES),
            "resource": f"{SERVER_BASE_URL}/mcp",
        },
        follow_redirects=False,
    )
    consent_url = authorize.headers["location"]
    consent_page = client.get(consent_url)
    csrf_token = re.search(r'name="csrf_token" value="([^"]+)"', consent_page.text)
    assert csrf_token is not None
    approval = client.post(
        "/consent",
        data={
            "txn_id": parse_qs(urlsplit(consent_url).query)["txn_id"][0],
            "action": "approve",
            "csrf_token": csrf_token.group(1),
        },
        follow_redirects=False,
    )
    return client_id, approval.headers["location"]


def _sign_in_through_proxy(client: TestClient) -> str:
    """Sign in through the OAuth proxy with Azure AD mocked; returns the JWT issued by the proxy"""
    _, tokens = _sign_in_and_get_tokens(client, azure_ad_scope=" ".join(SHAREPOINT_SCOPES))
    return tokens["access_token"]


def _sign_in_and_get_tokens(
    client: TestClient, azure_ad_scope: str
) -> tuple[str, dict[str, Any]]:
    """Sign in through the OAuth proxy with Azure AD mocked; returns the client ID and the proxy's token response

    azure_ad_scope is the scope that the mocked Azure AD returns in its token response.
    """
    code_verifier = secrets.token_urlsafe(32)
    code_challenge = (
        base64.urlsafe_b64encode(hashlib.sha256(code_verifier.encode()).digest())
        .rstrip(b"=")
        .decode()
    )
    client_id, azure_ad_authorize_url = _approve_consent(client, code_challenge)
    state = parse_qs(urlsplit(azure_ad_authorize_url).query)["state"][0]
    azure_ad_tokens = {
        "access_token": MICROSOFT_TOKEN_FROM_SIGN_IN,
        "token_type": "Bearer",
        "expires_in": 3600,
        "scope": azure_ad_scope,
        "refresh_token": "microsoft-refresh-token-from-sign-in",
    }
    # Azure AD redirects the browser to the proxy's callback, and the proxy exchanges the code
    with patch.object(
        AsyncOAuth2Client, "fetch_token", AsyncMock(return_value=azure_ad_tokens)
    ):
        callback = client.get(
            "/auth/callback",
            params={"code": "azure-ad-code", "state": state},
            follow_redirects=False,
        )
    client_code = parse_qs(urlsplit(callback.headers["location"]).query)["code"][0]
    token = client.post(
        "/token",
        data={
            "grant_type": "authorization_code",
            "code": client_code,
            "redirect_uri": CLIENT_REDIRECT_URI,
            "client_id": client_id,
            "code_verifier": code_verifier,
        },
    )
    return client_id, token.json()


def _post_mcp(
    client: TestClient,
    token: str | None,
    message: dict[str, Any],
    session_id: str | None = None,
) -> httpx.Response:
    """Send one JSON-RPC message to the MCP endpoint"""
    headers = {"Accept": "application/json, text/event-stream"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    if session_id:
        headers["mcp-session-id"] = session_id
    return client.post("/mcp", headers=headers, json={"jsonrpc": "2.0", **message})


def _call_search_tool(client: TestClient, token: str | None) -> httpx.Response:
    """Start an MCP session and call sharepoint_docs_search; returns the response that failed, or the tool call's"""
    initialize = _post_mcp(
        client,
        token,
        {
            "id": 1,
            "method": "initialize",
            "params": {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "test", "version": "1"},
            },
        },
    )
    if initialize.status_code != 200:
        return initialize
    session_id = initialize.headers.get("mcp-session-id")
    _post_mcp(client, token, {"method": "notifications/initialized"}, session_id)
    return _post_mcp(
        client,
        token,
        {
            "id": 2,
            "method": "tools/call",
            "params": {"name": "sharepoint_docs_search", "arguments": {"query": "x"}},
        },
        session_id,
    )


def _tool_result(response: httpx.Response) -> dict[str, Any]:
    """Read the JSON-RPC result from an SSE response"""
    for line in response.text.splitlines():
        if line.startswith("data: "):
            return json.loads(line[len("data: ") :])["result"]
    raise AssertionError(f"No SSE data in response: {response.text[:200]}")


def _token_sent_to_sharepoint(search_client_class: Mock) -> str:
    """Return the token the tool gave to SharePointSearchClient"""
    return search_client_class.call_args.kwargs["auth"].get_access_token()


class TestGetTokenFromRequest:
    """_get_token_from_request function tests"""

    @pytest.mark.unit
    def test_get_token_from_authorization_header(self):
        """Test token retrieval from Authorization header when FastMCP context has no token"""
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": "Bearer test-token-from-header"}

        with patch("src.server.get_http_request", return_value=mock_request):
            with patch("src.server.get_access_token", return_value=None):
                token = _get_token_from_request(mock_ctx)

        assert token == "test-token-from-header"

    @pytest.mark.unit
    def test_get_token_from_authorization_header_without_bearer_prefix(self):
        """Test that token without 'Bearer ' prefix is ignored"""
        # Mock get_http_request from dependencies
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": "test-token-without-prefix"}

        with patch("src.server.get_http_request", return_value=mock_request):
            with patch("src.server.get_access_token", return_value=None):
                token = _get_token_from_request(mock_ctx)

        # Should fallback to None since no valid header and no OAuth token
        assert token is None

    @pytest.mark.unit
    def test_get_token_from_fastmcp_oauth_context(self):
        """Test token retrieval from FastMCP OAuth context"""
        mock_ctx = Mock(spec=Context)

        mock_access_token = Mock(spec=AccessToken)
        mock_access_token.token = "test-oauth-token"

        with patch(
            "src.server.get_http_request",
            side_effect=RuntimeError("Not in HTTP context"),
        ):
            with patch("src.server.get_access_token", return_value=mock_access_token):
                token = _get_token_from_request(mock_ctx)

        assert token == "test-oauth-token"

    @pytest.mark.unit
    def test_priority_oauth_context_over_authorization_header(self):
        """Test that FastMCP OAuth context takes priority over Authorization header

        With the OAuth proxy sign-in, the Authorization header carries the JWT issued
        by the proxy, while the FastMCP context carries the Microsoft token for SharePoint.
        """
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": "Bearer proxy-issued-jwt"}

        mock_access_token = Mock(spec=AccessToken)
        mock_access_token.token = "sharepoint-token"

        with patch("src.server.get_http_request", return_value=mock_request):
            with patch("src.server.get_access_token", return_value=mock_access_token):
                token = _get_token_from_request(mock_ctx)

        assert token == "sharepoint-token"

    @pytest.mark.unit
    def test_no_token_available(self):
        """Test when no token is available from any source"""
        mock_ctx = Mock(spec=Context)

        with patch(
            "src.server.get_http_request",
            side_effect=RuntimeError("Not in HTTP context"),
        ):
            with patch("src.server.get_access_token", return_value=None):
                token = _get_token_from_request(mock_ctx)

        assert token is None

    @pytest.mark.unit
    def test_no_context_provided(self):
        """Test when no context is provided (ctx=None)"""
        mock_access_token = Mock(spec=AccessToken)
        mock_access_token.token = "oauth-token"

        with patch("src.server.get_access_token", return_value=mock_access_token):
            token = _get_token_from_request(None)

        assert token == "oauth-token"

    @pytest.mark.unit
    def test_attribute_error_handling(self):
        """Test handling of AttributeError when accessing HTTP context"""
        mock_ctx = Mock(spec=Context)

        with patch(
            "src.server.get_http_request",
            side_effect=AttributeError("No such attribute"),
        ):
            with patch("src.server.get_access_token", return_value=None):
                token = _get_token_from_request(mock_ctx)

        assert token is None

    @pytest.mark.unit
    def test_empty_authorization_header(self):
        """Test empty Authorization header"""
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": ""}

        with patch("src.server.get_http_request", return_value=mock_request):
            with patch("src.server.get_access_token", return_value=None):
                token = _get_token_from_request(mock_ctx)

        assert token is None

    @pytest.mark.unit
    def test_bearer_prefix_case_insensitive(self):
        """Test that 'Bearer ' prefix is case-insensitive"""
        # Mock get_http_request from dependencies
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": "bearer lowercase-token"}

        with patch("src.server.get_http_request", return_value=mock_request):
            with patch("src.server.get_access_token", return_value=None):
                token = _get_token_from_request(mock_ctx)

        # Should match lowercase "bearer"
        assert token == "lowercase-token"


class TestCreateAuthProvider:
    """_create_auth_provider function tests (OAuth mode)"""

    @pytest.mark.unit
    def test_direct_token_rejected_by_default(self, create_oauth_provider):
        """Test that tokens not issued by the OAuth proxy are rejected when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is unset"""
        provider = create_oauth_provider()

        access_token = asyncio.run(provider.verify_token("token-from-azure-ad"))

        assert access_token is None

    @pytest.mark.unit
    def test_direct_token_accepted_when_allowed(self, create_oauth_provider):
        """Test that direct tokens that SharePoint accepts are accepted when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is true"""
        provider = create_oauth_provider(allow_direct_token="true")

        access_token = asyncio.run(provider.verify_token(DIRECT_MICROSOFT_TOKEN))

        assert access_token is not None
        assert access_token.token == DIRECT_MICROSOFT_TOKEN
        # FastMCP rejects requests whose token lacks the required scopes
        assert set(SHAREPOINT_SCOPES) <= set(access_token.scopes)

    @pytest.mark.unit
    def test_upstream_authorize_url_excludes_resource(self, create_oauth_provider):
        """Test that the resource parameter from MCP clients is not sent to Azure AD

        Azure AD v2.0 doesn't support the 'resource' parameter (RFC 8707).
        """
        app = FastMCP("test", auth=create_oauth_provider()).http_app()

        with TestClient(app, base_url=SERVER_BASE_URL) as client:
            _, upstream_url = _approve_consent(client, code_challenge="a" * 43)

        assert upstream_url.startswith(str(AZURE_OIDC_CONFIG.authorization_endpoint))
        assert "resource" not in parse_qs(urlsplit(upstream_url).query)


class TestOAuthProxyRefresh:
    """Refreshing tokens issued through the OAuth proxy"""

    @pytest.mark.unit
    @pytest.mark.parametrize(
        "azure_ad_scope",
        [
            " ".join(SHAREPOINT_SCOPES),
            "https://test.sharepoint.com/AllSites.Read",
            "https://test.sharepoint.com/AllSites.Read https://test.sharepoint.com/.default",
        ],
    )
    @pytest.mark.parametrize("client_sends_scope", [True, False])
    def test_refresh_requests_the_required_scopes(
        self,
        create_oauth_app,
        search_client_class,
        azure_ad_scope,
        client_sends_scope,
    ):
        """Test that refresh asks Azure AD for the required scopes, whatever scope Azure AD returned at sign-in

        The proxy stores the scopes in Azure AD's token response and reuses them on refresh.
        This relies on overriding FastMCP's internal _translate_scopes_from_idp, so this test
        catches a FastMCP update that stops calling it.
        """
        upstream_refresh = AsyncMock(
            return_value={
                "access_token": MICROSOFT_TOKEN_FROM_REFRESH,
                "token_type": "Bearer",
                "expires_in": 3600,
                "scope": azure_ad_scope,
                "refresh_token": "microsoft-refresh-token-from-refresh",
            }
        )
        with TestClient(create_oauth_app(), base_url=SERVER_BASE_URL) as client:
            client_id, tokens = _sign_in_and_get_tokens(client, azure_ad_scope)
            refresh_request = {
                "grant_type": "refresh_token",
                "refresh_token": tokens["refresh_token"],
                "client_id": client_id,
            }
            if client_sends_scope:
                refresh_request["scope"] = " ".join(SHAREPOINT_SCOPES)
            with patch.object(AsyncOAuth2Client, "refresh_token", upstream_refresh):
                refreshed = client.post("/token", data=refresh_request)
            assert refreshed.status_code == 200, refreshed.text
            response = _call_search_tool(client, refreshed.json()["access_token"])

        assert upstream_refresh.call_args.kwargs["scope"] == " ".join(SHAREPOINT_SCOPES)
        assert response.status_code == 200
        assert (
            _token_sent_to_sharepoint(search_client_class)
            == MICROSOFT_TOKEN_FROM_REFRESH
        )


class TestOAuthModeHttpRequests:
    """MCP requests over HTTP in OAuth mode: which requests are accepted, and which token reaches SharePoint"""

    @pytest.mark.unit
    def test_direct_token_rejected_by_default(
        self, create_oauth_app, search_client_class
    ):
        """Test that a token passed directly gets 401 when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is unset"""
        with TestClient(create_oauth_app(), base_url=SERVER_BASE_URL) as client:
            response = _call_search_tool(client, DIRECT_MICROSOFT_TOKEN)

        assert response.status_code == 401
        search_client_class.assert_not_called()

    @pytest.mark.unit
    def test_direct_token_sent_to_sharepoint_when_allowed(
        self, create_oauth_app, search_client_class, sharepoint_token_checks
    ):
        """Test that a token passed directly reaches SharePoint when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is true

        FastMCP returns 403 here if the direct token verifier doesn't grant the required scopes.
        """
        app = create_oauth_app(allow_direct_token="true")

        with TestClient(app, base_url=SERVER_BASE_URL) as client:
            response = _call_search_tool(client, DIRECT_MICROSOFT_TOKEN)

        assert response.status_code == 200
        assert _tool_result(response)["isError"] is False
        assert _token_sent_to_sharepoint(search_client_class) == DIRECT_MICROSOFT_TOKEN
        assert sharepoint_token_checks == [DIRECT_MICROSOFT_TOKEN]

    @pytest.mark.unit
    def test_direct_token_rejected_when_sharepoint_rejects_it(
        self, create_oauth_app, search_client_class, sharepoint_token_checks
    ):
        """Test that a token SharePoint rejects gets 401 even when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is true"""
        app = create_oauth_app(allow_direct_token="true")

        with TestClient(app, base_url=SERVER_BASE_URL) as client:
            response = _call_search_tool(client, "not-a-sharepoint-token")

        assert response.status_code == 401
        search_client_class.assert_not_called()
        assert sharepoint_token_checks == ["not-a-sharepoint-token"]

    @pytest.mark.unit
    def test_proxy_jwt_the_proxy_no_longer_accepts_gets_401_when_direct_token_allowed(
        self,
        create_oauth_app,
        search_client_class,
        sharepoint_token_checks,
        tmp_path,
        monkeypatch,
    ):
        """Test that a proxy JWT gets 401 after the server loses its sign-in data, so that the MCP client signs in again

        The JWT signing key comes from the client secret and stays the same, but the
        sign-in data under a new FastMCP home directory no longer has the token.
        """
        with TestClient(create_oauth_app(), base_url=SERVER_BASE_URL) as client:
            proxy_jwt = _sign_in_through_proxy(client)

        monkeypatch.setattr(fastmcp.settings, "home", tmp_path / "sign-in-data-lost")
        app = create_oauth_app(allow_direct_token="true")
        with TestClient(app, base_url=SERVER_BASE_URL) as client:
            response = _call_search_tool(client, proxy_jwt)

        assert response.status_code == 401
        search_client_class.assert_not_called()
        assert sharepoint_token_checks == [proxy_jwt]

    @pytest.mark.unit
    def test_request_without_token_rejected_when_direct_token_allowed(
        self, create_oauth_app, search_client_class
    ):
        """Test that a request without a token gets 401 even when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is true"""
        app = create_oauth_app(allow_direct_token="true")

        with TestClient(app, base_url=SERVER_BASE_URL) as client:
            response = _call_search_tool(client, token=None)

        assert response.status_code == 401
        search_client_class.assert_not_called()

    @pytest.mark.unit
    @pytest.mark.parametrize("allow_direct_token", [None, "true"])
    def test_microsoft_token_sent_to_sharepoint_after_proxy_sign_in(
        self,
        create_oauth_app,
        search_client_class,
        sharepoint_token_checks,
        allow_direct_token,
    ):
        """Test that SharePoint receives the Microsoft token, not the JWT the proxy gave the MCP client

        The proxy accepts its own JWT, so the direct token check doesn't ask SharePoint.
        """
        app = create_oauth_app(allow_direct_token)

        with TestClient(app, base_url=SERVER_BASE_URL) as client:
            proxy_jwt = _sign_in_through_proxy(client)
            response = _call_search_tool(client, proxy_jwt)

        assert proxy_jwt != MICROSOFT_TOKEN_FROM_SIGN_IN
        assert response.status_code == 200
        assert _tool_result(response)["isError"] is False
        assert (
            _token_sent_to_sharepoint(search_client_class)
            == MICROSOFT_TOKEN_FROM_SIGN_IN
        )
        assert sharepoint_token_checks == []
