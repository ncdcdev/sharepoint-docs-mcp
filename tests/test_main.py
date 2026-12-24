"""Tests for the server startup (src/main.py)"""

import logging
import os
from unittest.mock import Mock, patch

import pytest

from src.config import SharePointConfig
from src.main import main


@pytest.fixture
def restore_root_logger():
    """Restore the root logger that main() reconfigures through setup_logging()"""
    root_logger = logging.getLogger()
    level = root_logger.level
    handlers = root_logger.handlers[:]
    yield
    root_logger.setLevel(level)
    root_logger.handlers[:] = handlers


class TestStartupLog:
    """Logs written when the HTTP server starts"""

    @pytest.mark.unit
    def test_logs_how_to_allow_direct_tokens_by_default(
        self, monkeypatch, capsys, restore_root_logger
    ):
        """Test that OAuth mode startup logs how to accept direct tokens when SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN is unset

        The log level is left as main() sets it, so that the test fails if the
        message is written before setup_logging() enables INFO logs.
        """
        env = {
            "SHAREPOINT_AUTH_MODE": "oauth",
            "SHAREPOINT_BASE_URL": "https://test.sharepoint.com",
            "SHAREPOINT_TENANT_ID": "test-tenant-id",
            "SHAREPOINT_OAUTH_CLIENT_ID": "test-client-id",
            "SHAREPOINT_OAUTH_CLIENT_SECRET": "test-client-secret",
        }
        with patch.dict(os.environ, env, clear=True):
            monkeypatch.setattr("src.main.config", SharePointConfig())
        monkeypatch.setattr("src.main.register_tools", Mock())
        monkeypatch.setattr("src.main.mcp", Mock())

        main(transport="http", host="127.0.0.1", port=8000)

        assert "set SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN=true" in capsys.readouterr().err
