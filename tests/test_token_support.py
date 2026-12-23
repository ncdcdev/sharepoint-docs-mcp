"""Tests for OAuth mode token handling (token retrieval and auth provider)"""

import asyncio
import os
import re
from unittest.mock import Mock, patch
from urllib.parse import parse_qs, urlsplit

import fastmcp
import pytest
from fastmcp import Context, FastMCP
from fastmcp.server.auth import AccessToken
from fastmcp.server.auth.oidc_proxy import OIDCConfiguration, OIDCProxy
from starlette.testclient import TestClient

from src.config import SharePointConfig
from src.server import _create_auth_provider, _get_token_from_request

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
def create_oauth_provider(tmp_path, monkeypatch):
    """Create the OAuth mode auth provider without fetching the Azure AD OIDC config"""
    # The OAuth proxy stores registered clients under FastMCP's home directory
    monkeypatch.setattr(fastmcp.settings, "home", tmp_path)

    def _create(allow_direct_token: str | None = None):
        with (
            patch("src.server.config", create_oauth_config(allow_direct_token)),
            patch.object(
                OIDCProxy, "get_oidc_configuration", return_value=AZURE_OIDC_CONFIG
            ),
        ):
            return _create_auth_provider()

    return _create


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
        """Test that direct tokens are accepted when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is true"""
        provider = create_oauth_provider(allow_direct_token="true")

        access_token = asyncio.run(provider.verify_token("token-from-azure-ad"))

        assert access_token is not None
        assert access_token.token == "token-from-azure-ad"
        # FastMCP rejects requests whose token lacks the required scopes
        assert set(SHAREPOINT_SCOPES) <= set(access_token.scopes)

    @pytest.mark.unit
    def test_upstream_authorize_url_excludes_resource(self, create_oauth_provider):
        """Test that the resource parameter from MCP clients is not sent to Azure AD

        Azure AD v2.0 doesn't support the 'resource' parameter (RFC 8707).
        """
        provider = create_oauth_provider()
        app = FastMCP("test", auth=provider).http_app()
        client_redirect_uri = "http://localhost:1234/callback"

        with TestClient(app, base_url=SERVER_BASE_URL) as client:
            registration = client.post(
                "/register",
                json={
                    "redirect_uris": [client_redirect_uri],
                    "token_endpoint_auth_method": "none",
                },
            )
            authorize = client.get(
                "/authorize",
                params={
                    "response_type": "code",
                    "client_id": registration.json()["client_id"],
                    "redirect_uri": client_redirect_uri,
                    "code_challenge": "a" * 43,
                    "code_challenge_method": "S256",
                    "state": "test-state",
                    "scope": " ".join(SHAREPOINT_SCOPES),
                    "resource": f"{SERVER_BASE_URL}/mcp",
                },
                follow_redirects=False,
            )
            consent_url = authorize.headers["location"]
            consent_page = client.get(consent_url)
            csrf_token = re.search(
                r'name="csrf_token" value="([^"]+)"', consent_page.text
            )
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

        upstream_url = approval.headers["location"]
        assert upstream_url.startswith(str(AZURE_OIDC_CONFIG.authorization_endpoint))
        assert "resource" not in parse_qs(urlsplit(upstream_url).query)
