# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Changed
- **Breaking**: In OAuth mode, tokens passed directly in the Authorization header are accepted only when `SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN=true` is set. By default, only tokens issued through the FastMCP OAuth flow are accepted
- **Breaking**: MCP clients that connected through the FastMCP OAuth flow must sign in again after upgrading, because the server now gives them its own token instead of the Microsoft token, and keeps client registrations in a new location. If a client shows "Client Not Registered", delete the authentication data it saved for this server and connect again. See "Sign-in Data Storage" in [docs/setup.md](docs/setup.md)
- **Breaking**: When the HTTP server listens on a loopback address (the default `--host 127.0.0.1`), requests whose `Host` header is not `127.0.0.1`, `localhost`, `::1` or the listening address are rejected with 421 Misdirected Request. If a reverse proxy or tunnel passes the public host name to the server, add it to `FASTMCP_HTTP_ALLOWED_HOSTS`. If the proxy instead sends its upstream address as `Host` (nginx does by default), approving the consent screen in the OAuth flow fails with 403 Forbidden Origin. Make the proxy pass the public host name, or add the public origin to `FASTMCP_HTTP_ALLOWED_ORIGINS`. See "Running Behind a Reverse Proxy or Tunnel" in [docs/setup.md](docs/setup.md)
- **Breaking**: `SHAREPOINT_OAUTH_ALLOWED_REDIRECT_URIS` is now enforced when MCP clients register and when they sign in. Previously, a client could use a redirect URI outside the list if it had registered that URI itself. If this variable is set, clients whose redirect URIs are outside the list are rejected with `invalid_redirect_uri`. Add their patterns to the list to keep using them
- FastMCP now sends a request to `https://pypi.org/pypi/fastmcp/json` at startup to check for a newer version, in every mode including stdio. The result is cached for 12 hours under `FASTMCP_HOME`. Set `FASTMCP_CHECK_FOR_UPDATES=off` to stop the request
- Signing in through the FastMCP OAuth flow now shows FastMCP's consent screen before the Microsoft sign-in. The screen shows which MCP client is connecting and where the authorization code will be sent

### Security
- Upgraded FastMCP to 3.x (3.4.17 or later) and updated dependencies with security advisories
- Fixed CVE-2026-27124 ([GHSA-rww4-4w9c-7733](https://github.com/advisories/GHSA-rww4-4w9c-7733), high severity), which affects OAuth mode. Before FastMCP 3.2.0, the OAuth proxy did not check that the browser returning from the Microsoft sign-in had approved the MCP client. An attacker could get a signed-in user to open a crafted sign-in link and receive a token for this server tied to that user's account. Certificate mode is not affected
- In OAuth mode with `SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN=true`, a token passed directly is accepted only when SharePoint accepts it. Before accepting the token, the server sends it to the SharePoint root site, and returns 401 if SharePoint rejects it or can't be reached. Previously, any non-empty string passed authentication, and a token that the OAuth proxy no longer accepted got no 401. See "Method 2" in [docs/setup.md](docs/setup.md)

## [0.5.0] - 2026-02-11

### Added
- Cell style information retrieval with `include_cell_styles` parameter (#51)
- Automatic frozen row header detection with `include_frozen_rows` parameter (#48)
- Optional axis range expansion with `expand_axis_range` parameter (default: false) (#47, #53)
- Metadata-only mode with `metadata_only` parameter for efficient Excel file inspection

### Changed
- Improved token efficiency by omitting redundant Excel response fields (#44, #52)
- Enhanced header detection logic to prevent excessive data reads
- Optimized cell style retrieval with caching mechanism (#51)

### Fixed
- Refactored header detection to reduce code duplication (#58)
- Fixed freeze_panes scroll position bug
- Improved merged cell handling and cache efficiency (#35, #39, #40)
- Strengthened security validation for Excel operations

### Performance
- Eliminated duplicate range normalization in merged cell cache (#39, #40)
- Optimized test performance and reduced warning logs (#52)

### Documentation
- Updated MCP tool description guidelines based on lessons learned
- Clarified parameter behavior and validation rules
- Improved docstrings for better API understanding

## [0.4.0] - Previous Release

Initial release with SharePoint Excel operations support.

[Unreleased]: https://github.com/ncdcdev/sharepoint-docs-mcp/compare/v0.5.2...HEAD
[0.5.0]: https://github.com/ncdcdev/sharepoint-docs-mcp/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/ncdcdev/sharepoint-docs-mcp/releases/tag/v0.4.0
