"""Verifier for tokens passed directly in the Authorization header in OAuth mode"""

import logging

import httpx
from fastmcp.server.auth import AccessToken, TokenVerifier
from fastmcp.utilities.token_cache import TokenCache

# How long an accepted token is reused before SharePoint is asked again
ACCEPTED_TOKEN_CACHE_SECONDS = 300
SHAREPOINT_CHECK_TIMEOUT_SECONDS = 10


class SharePointDirectTokenVerifier(TokenVerifier):
    """Accept a token passed directly only when SharePoint accepts it

    The token is issued for SharePoint, not for this server, and Microsoft asks
    apps not to validate or read tokens for APIs they don't own. So this verifier
    doesn't read the token. It sends the token to SharePoint and lets SharePoint
    decide:

    - 2xx: accepted
    - 403: accepted. SharePoint recognized the token, but the user can't open
      the root site; the token can still be used for other sites
    - 401: rejected
    - anything else, or no answer: rejected, because SharePoint gave no answer
      about the token. The result is not reused, since the cause may be temporary

    Accepted tokens are reused for a while so that SharePoint is not asked on
    every MCP request.
    """

    def __init__(
        self,
        *,
        base_url: str,
        required_scopes: list[str],
        transport: httpx.AsyncBaseTransport | None = None,
    ):
        """Create the verifier

        Args:
            base_url: SharePoint tenant URL (SHAREPOINT_BASE_URL). The check
                requests its root site.
            required_scopes: Scopes given to accepted tokens, so that FastMCP's
                scope check passes
            transport: HTTP transport for the request to SharePoint; tests
                replace it
        """
        super().__init__(required_scopes=required_scopes)
        self._check_url = f"{base_url.rstrip('/')}/_api/web?$select=Id"
        self._transport = transport
        self._accepted_tokens = TokenCache(ttl_seconds=ACCEPTED_TOKEN_CACHE_SECONDS)

    async def verify_token(self, token: str) -> AccessToken | None:
        """Return the access token if SharePoint accepts it, otherwise None"""
        if not token:
            return None

        is_cached, cached_token = self._accepted_tokens.get(token)
        if is_cached:
            return cached_token

        status_code = await self._ask_sharepoint(token)
        if status_code is None:
            return None
        if status_code == 401:
            logging.info("SharePoint rejected a token passed directly (401).")
            return None
        if not (200 <= status_code < 300 or status_code == 403):
            logging.warning(
                f"Could not check a token passed directly: SharePoint returned {status_code}."
            )
            return None

        access_token = AccessToken(
            token=token,
            client_id="azure-ad-sharepoint",
            scopes=self.required_scopes or [],
            expires_at=None,
        )
        self._accepted_tokens.set(token, access_token)
        return access_token

    async def _ask_sharepoint(self, token: str) -> int | None:
        """Send the token to SharePoint and return the status code, or None if the request fails"""
        try:
            async with httpx.AsyncClient(
                transport=self._transport, timeout=SHAREPOINT_CHECK_TIMEOUT_SECONDS
            ) as client:
                response = await client.get(
                    self._check_url,
                    headers={
                        "Authorization": f"Bearer {token}",
                        "Accept": "application/json;odata=nometadata",
                    },
                )
        except httpx.HTTPError as e:
            logging.warning(
                f"Could not check a token passed directly: the request to SharePoint failed ({type(e).__name__})."
            )
            return None
        return response.status_code
