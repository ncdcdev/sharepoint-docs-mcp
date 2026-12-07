"""Tests for direct token support in Authorization header"""

import asyncio
from unittest.mock import Mock, patch

import pytest
from fastmcp import Context, settings
from fastmcp.server.auth import AccessToken
from fastmcp.server.auth.oidc_proxy import OIDCConfiguration, OIDCProxy

from src.server import (
    SharePointTokenVerifier,
    _create_auth_provider,
    _get_token_from_request,
)


class TestGetTokenFromRequest:
    """_get_token_from_request function tests"""

    @pytest.mark.unit
    def test_get_token_from_authorization_header(self):
        """Test token retrieval from Authorization header"""
        # Mock get_http_request from dependencies
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": "Bearer test-token-from-header"}

        with patch("src.server.get_http_request", return_value=mock_request):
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
    def test_priority_authorization_header_over_oauth(self):
        """Test that Authorization header takes priority over OAuth context"""
        # Mock get_http_request from dependencies
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": "Bearer header-token"}

        mock_access_token = Mock(spec=AccessToken)
        mock_access_token.token = "oauth-token"

        with patch("src.server.get_http_request", return_value=mock_request):
            with patch("src.server.get_access_token", return_value=mock_access_token):
                token = _get_token_from_request(mock_ctx)

        # Authorization header should take priority
        assert token == "header-token"

    @pytest.mark.unit
    def test_no_token_available(self):
        """Test when no token is available from any source"""
        mock_ctx = Mock(spec=Context)
        mock_ctx.get_http_request.side_effect = RuntimeError("Not in HTTP context")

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
        mock_ctx.get_http_request.side_effect = AttributeError("No such attribute")

        mock_access_token = Mock(spec=AccessToken)
        mock_access_token.token = "oauth-token"

        with patch("src.server.get_access_token", return_value=mock_access_token):
            token = _get_token_from_request(mock_ctx)

        assert token == "oauth-token"

    @pytest.mark.unit
    def test_empty_authorization_header(self):
        """Test empty Authorization header"""
        mock_ctx = Mock(spec=Context)
        mock_request = Mock()
        mock_request.headers = {"Authorization": ""}
        mock_ctx.get_http_request.return_value = mock_request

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


@pytest.mark.unit
def test_oauth_provider_accepts_registered_upstream_token(mock_config, tmp_path):
    """Microsoft発行トークンをOAuthプロキシの検証器へ渡す契約を確認する。"""
    valid_token = "registered-microsoft-access-token"
    mock_config.is_oauth_mode = True
    mock_config.oauth_client_id = "oauth-client-id"
    mock_config.oauth_client_secret = "oauth-client-secret"
    mock_config.tenant_id = "tenant-id"
    mock_config.site_url = "https://tenant.sharepoint.com/sites/site"
    mock_config.oauth_server_base_url = "http://localhost:8000"
    mock_config.get_oauth_allowed_redirect_uris.return_value = ["http://localhost:*"]
    oidc_config = OIDCConfiguration(
        strict=False,
        authorization_endpoint="http://oidc-fixture/authorize",
        token_endpoint="http://oidc-fixture/token",
    )

    async def verify_registered_token(
        _verifier: SharePointTokenVerifier, token: str
    ) -> AccessToken | None:
        if token != valid_token:
            return None
        return AccessToken(
            token=token,
            client_id="azure-ad-sharepoint",
            scopes=["sharepoint.read"],
        )

    with (
        patch("src.server.config", mock_config),
        patch.object(OIDCProxy, "get_oidc_configuration", return_value=oidc_config),
        patch.object(settings, "home", tmp_path),
        patch.object(SharePointTokenVerifier, "verify_token", verify_registered_token),
    ):
        provider = _create_auth_provider()
        accepted = asyncio.run(provider.load_access_token(valid_token))

    assert accepted is not None
    assert accepted.token == valid_token
