from datetime import UTC, datetime, timedelta
from unittest.mock import Mock, patch

import jwt
import pytest
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.x509.oid import NameOID

from src.sharepoint_auth import SharePointCertificateAuth


@pytest.mark.unit
def test_certificate_auth_requests_and_returns_access_token():
    private_key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    subject = x509.Name(
        [x509.NameAttribute(NameOID.COMMON_NAME, "sharepoint-auth-test")]
    )
    certificate = (
        x509.CertificateBuilder()
        .subject_name(subject)
        .issuer_name(subject)
        .public_key(private_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(datetime.now(UTC) - timedelta(minutes=1))
        .not_valid_after(datetime.now(UTC) + timedelta(hours=1))
        .sign(private_key, hashes.SHA256())
    )
    certificate_text = certificate.public_bytes(serialization.Encoding.PEM).decode()
    private_key_text = private_key.private_bytes(
        serialization.Encoding.PEM,
        serialization.PrivateFormat.PKCS8,
        serialization.NoEncryption(),
    ).decode()

    tenant_id = "test-tenant"
    client_id = "test-client"
    site_url = "https://contoso.sharepoint.com/sites/accounting"
    expected_audience = (
        f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
    )
    response = Mock()
    response.json.return_value = {
        "access_token": "fixture-access-token",
        "expires_in": "3600",
    }

    auth = SharePointCertificateAuth(
        tenant_id=tenant_id,
        client_id=client_id,
        site_url=site_url,
        certificate_text=certificate_text,
        private_key_text=private_key_text,
    )

    with patch("src.sharepoint_auth.requests.post", return_value=response) as post:
        access_token = auth.get_access_token()

    assert access_token == "fixture-access-token"
    response.raise_for_status.assert_called_once_with()
    post.assert_called_once()
    request_data = post.call_args.kwargs["data"]
    claims = jwt.decode(
        request_data["client_assertion"],
        certificate.public_key(),
        algorithms=["RS256"],
        audience=expected_audience,
    )
    assert claims["iss"] == client_id
    assert claims["sub"] == client_id
    assert request_data["scope"] == "https://contoso.sharepoint.com/.default"
