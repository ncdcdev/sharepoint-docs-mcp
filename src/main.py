import logging

import typer

from src.config import config
from src.server import mcp, register_tools, setup_logging

# typerアプリケーションを作成
app = typer.Typer()


@app.command()
def main(
    transport: str = typer.Option(
        "stdio",
        "--transport",
        help="使用するトランスポートプロトコル ('stdio' または 'http')。",
    ),
    host: str = typer.Option(
        "127.0.0.1", "--host", help="HTTPサーバーのホスト（httpモードのみ）。"
    ),
    port: int = typer.Option(
        8000, "--port", help="HTTPサーバーのポート（httpモードのみ）。"
    ),
):
    """
    stdioまたはhttpトランスポートでMCPサーバーを起動します。
    """
    setup_logging()

    # OAuth認証モードのバリデーション
    if config.is_oauth_mode and transport == "stdio":
        logging.error(
            "OAuth authentication mode is only supported with 'http' transport. "
            "Please use --transport http or switch to certificate authentication mode."
        )
        raise typer.Exit(code=1)

    register_tools()

    if transport == "stdio":
        logging.info("Starting MCP server with stdio transport...")
        mcp.run()  # transport='stdio'がデフォルト
    elif transport == "http":
        logging.info(f"Starting MCP server with http transport on {host}:{port}...")

        # OAuthモードの情報を表示
        if config.is_oauth_mode:
            logging.info(
                "OAuth authentication mode enabled. "
                "FastMCP AzureProvider handles authentication via /auth/callback endpoint."
            )
            # Logged here, not in _create_auth_provider, because that runs when
            # src.server is imported, before setup_logging() enables INFO logs
            if not config.oauth_allow_direct_token:
                logging.info(
                    "Tokens passed directly in the Authorization header are rejected with 401. "
                    "To accept them, set SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN=true."
                )

        # HTTPサーバー起動
        mcp.run(transport="http", host=host, port=port)
    else:
        logging.error(f"Invalid transport: {transport}. Please use 'stdio' or 'http'.")
        raise typer.Exit(code=1)


if __name__ == "__main__":
    app()
