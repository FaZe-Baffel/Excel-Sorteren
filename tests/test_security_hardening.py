import io
import os
from datetime import timedelta
from unittest.mock import Mock

import jwt as pyjwt
import pytest
from openpyxl import Workbook

import web_app
from web_app import Base, ProcessingJob, User, app, db_session, engine
from main import validate_public_api_base_url

VBA_MODULE = (
    'Attribute VB_Name = "ExcelSorterenAutomatisering"\r\n'
    "Option Explicit\r\n"
    "Public Sub VoegNieuwBedrijfToe()\r\n"
    "End Sub\r\n"
    "Public Sub RegistreerContactmoment()\r\n"
    "End Sub\r\n"
)

TEST_EMAIL = "beveiliging@example.com"
TEST_PASSWORD = "sterk-wachtwoord-1"


@pytest.fixture(autouse=True)
def fresh_state():
    Base.metadata.drop_all(engine)
    Base.metadata.create_all(engine)
    app.config.update(TESTING=True)
    web_app.results.clear()
    yield
    web_app.results.clear()


@pytest.fixture
def client():
    return app.test_client()


@pytest.fixture
def limiter_enabled():
    """Rate limiting is standaard actief; conftest reset de teller per test."""
    storage = getattr(web_app.limiter, "_storage", None)
    if storage is not None and hasattr(storage, "reset"):
        storage.reset()
    assert web_app.limiter.enabled
    yield web_app.limiter


def make_source_workbook():
    workbook = Workbook()
    workbook.active.append(["Bedrijfsnaam"])
    workbook.active.append(["Acme"])
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def mock_ai(monkeypatch):
    transform = Mock(
        return_value=(
            Workbook(),
            "def extract_tables(df):\n    return {}",
        )
    )
    vba = Mock(return_value=VBA_MODULE)
    monkeypatch.setattr(web_app, "request_transform", transform)
    monkeypatch.setattr(web_app, "request_vba_module", vba)
    return transform, vba


def register(client, email=TEST_EMAIL, password=TEST_PASSWORD):
    return client.post("/api/auth/register", json={"email": email, "password": password})


def auth_headers(client):
    response = register(client)
    assert response.status_code == 201, response.get_data(as_text=True)
    token = response.get_json()["token"]
    return {"Authorization": f"Bearer {token}"}


# --- 1. Uploadlimiet (413) ---------------------------------------------------


def test_max_content_length_is_25_mb():
    assert app.config["MAX_CONTENT_LENGTH"] == 25 * 1024 * 1024


def test_upload_larger_than_limit_returns_413_json(client, monkeypatch):
    monkeypatch.setitem(app.config, "MAX_CONTENT_LENGTH", 1024)
    big_file = io.BytesIO(b"PK\x03\x04" + b"x" * 2048)

    response = client.post(
        "/api/process",
        data={"file": (big_file, "groot.xlsx")},
        content_type="multipart/form-data",
    )

    assert response.status_code == 413
    assert response.get_json() == {"error": "Bestand is te groot (maximaal 25 MB)."}
    assert response.headers["Access-Control-Allow-Origin"] == "*"


# --- 2. Bestandsvalidatie ----------------------------------------------------


def test_process_rejects_non_xlsx_extension(client):
    response = client.post(
        "/api/process",
        data={"file": (io.BytesIO(b"PK\x03\x04data"), "bestand.csv")},
        content_type="multipart/form-data",
    )
    assert response.status_code == 400
    assert "error" in response.get_json()


def test_process_rejects_xlsx_name_without_zip_magic_bytes(client):
    response = client.post(
        "/api/process",
        data={"file": (io.BytesIO(b"dit is geen zip"), "bestand.xlsx")},
        content_type="multipart/form-data",
    )
    assert response.status_code == 400
    assert "error" in response.get_json()


def test_process_accepts_xlsx_extension_case_insensitive_with_valid_magic(
    client, monkeypatch
):
    mock_ai(monkeypatch)
    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "test-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "file": (make_source_workbook(), "BEDRIJVEN.XLSX"),
        },
        content_type="multipart/form-data",
    )
    assert response.status_code == 200, response.get_data(as_text=True)


# --- 3. SSRF-bescherming ------------------------------------------------------


@pytest.mark.parametrize(
    "base_url",
    [
        "https://169.254.169.254/latest/meta-data",
        "https://127.0.0.1/v1",
        "https://localhost/v1",
        "http://localhost:11434/v1",
        "http://127.0.0.1:11434/v1",
        "https://10.0.0.5/v1",
        "https://192.168.1.10/v1",
        "https://172.16.0.2/v1",
        "file:///etc/passwd",
        "http://example.com/v1",
    ],
)
def test_test_key_blocks_ssrf_targets(client, monkeypatch, base_url):
    openai_factory = Mock()
    monkeypatch.setattr(web_app, "OpenAI", openai_factory)

    response = client.post(
        "/api/test-key",
        json={
            "provider": "OpenAI",
            "api_key": "key",
            "base_url": base_url,
            "model": "model",
        },
    )

    assert response.status_code == 400
    assert "error" in response.get_json()
    openai_factory.assert_not_called()


def test_test_key_allows_public_https_url(client, monkeypatch):
    openai_client = Mock()
    monkeypatch.setattr(web_app, "OpenAI", Mock(return_value=openai_client))

    response = client.post(
        "/api/test-key",
        json={
            "provider": "OpenAI",
            "api_key": "key",
            "base_url": "https://api.example.test/v1",
            "model": "model",
        },
    )

    assert response.status_code == 200
    assert response.get_json() == {"valid": True}


@pytest.mark.parametrize(
    "base_url",
    [
        "https://169.254.169.254/latest",
        "http://localhost:11434/v1",
        "https://127.0.0.1/v1",
        "https://10.1.2.3/v1",
    ],
)
def test_process_blocks_ssrf_base_url(client, monkeypatch, base_url):
    transform, _vba = mock_ai(monkeypatch)

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "test-key",
            "base_url": base_url,
            "model": "example-model",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        content_type="multipart/form-data",
    )

    assert response.status_code == 400
    assert "error" in response.get_json()
    transform.assert_not_called()


@pytest.mark.parametrize(
    ("base_url", "should_raise"),
    [
        ("https://api.example.test/v1", False),
        ("https://api.openai.com/v1", False),
        ("http://api.example.test/v1", True),
        ("file:///etc/passwd", True),
        ("https://localhost/v1", True),
        ("https://sub.localhost/v1", True),
        ("https://127.0.0.1/v1", True),
        ("https://169.254.169.254/", True),
        ("https://10.0.0.1/v1", True),
        ("https://172.16.5.4/v1", True),
        ("https://192.168.0.1/v1", True),
        ("https://[::1]/v1", True),
        ("https://2130706433/v1", True),  # decimale notatie van 127.0.0.1
    ],
)
def test_validate_public_api_base_url_unit(base_url, should_raise):
    if should_raise:
        with pytest.raises(ValueError):
            validate_public_api_base_url(base_url)
    else:
        validate_public_api_base_url(base_url)


# --- 4. Wachtwoordbeleid & e-mailnormalisatie --------------------------------


def test_register_requires_minimum_password_length(client):
    assert register(client, password="kort").status_code == 400
    assert register(client, password="1234567").status_code == 400
    assert register(client, password="12345678").status_code == 201


def test_register_normalizes_email_to_lowercase_trimmed(client):
    response = register(client, email="  Gemengd@Example.COM  ")
    assert response.status_code == 201
    assert response.get_json()["user"]["email"] == "gemengd@example.com"

    with db_session() as session:
        user = session.query(User).filter_by(email="gemengd@example.com").one()
        assert user.email == "gemengd@example.com"

    login = client.post(
        "/api/auth/login",
        json={"email": "gemengd@example.com", "password": TEST_PASSWORD},
    )
    assert login.status_code == 200


# --- 5. JWT-hardening ----------------------------------------------------------


def test_jwt_without_exp_claim_is_rejected(client):
    register(client)
    token_without_exp = pyjwt.encode(
        {"sub": "1"}, os.environ["JWT_SECRET"], algorithm="HS256"
    )
    response = client.get(
        "/api/user/history", headers={"Authorization": f"Bearer {token_without_exp}"}
    )
    assert response.status_code == 401


def test_jwt_with_none_algorithm_is_rejected(client):
    register(client)
    now = web_app._utcnow()
    forged = pyjwt.encode(
        {"sub": "1", "exp": now + timedelta(hours=1)},
        key=None,
        algorithm="none",
    )
    response = client.get(
        "/api/user/history", headers={"Authorization": f"Bearer {forged}"}
    )
    assert response.status_code == 401


# --- 6. Rate limiting (429) ----------------------------------------------------


def test_login_rate_limit_returns_429_json_with_cors(client, limiter_enabled):
    payload = {"email": TEST_EMAIL, "password": TEST_PASSWORD}
    for _ in range(10):
        assert client.post("/api/auth/login", json=payload).status_code == 401

    response = client.post("/api/auth/login", json=payload)

    assert response.status_code == 429
    assert response.get_json() == {
        "error": "Te veel verzoeken. Probeer het over een minuut opnieuw."
    }
    assert response.headers["Access-Control-Allow-Origin"] == "*"


def test_register_rate_limit_returns_429(client, limiter_enabled):
    for i in range(10):
        response = register(client, email=f"gebruiker{i}@example.com")
        assert response.status_code == 201

    response = register(client, email="teveel@example.com")
    assert response.status_code == 429
    assert response.get_json() == {
        "error": "Te veel verzoeken. Probeer het over een minuut opnieuw."
    }


def test_test_key_rate_limit_allows_15_per_minute(client, limiter_enabled):
    for _ in range(15):
        assert client.post("/api/test-key", json={}).status_code == 400

    response = client.post("/api/test-key", json={})
    assert response.status_code == 429
    assert response.get_json() == {
        "error": "Te veel verzoeken. Probeer het over een minuut opnieuw."
    }


def test_process_rate_limit_returns_429_and_options_preflight_stays_open(
    client, limiter_enabled
):
    for _ in range(10):
        assert client.post("/api/process", data={}).status_code == 400

    limited = client.post("/api/process", data={})
    assert limited.status_code == 429
    assert limited.get_json() == {
        "error": "Te veel verzoeken. Probeer het over een minuut opnieuw."
    }
    assert limited.headers["Access-Control-Allow-Origin"] == "*"

    # OPTIONS preflight wordt nooit door de rate limiter geblokkeerd.
    preflight = client.options(
        "/api/process",
        headers={
            "Origin": "https://example.com",
            "Access-Control-Request-Method": "POST",
        },
    )
    assert preflight.status_code == 204


# --- 7. Opschoning van verlopen ProcessingJob-records ---------------------------


def test_expired_jobs_are_pruned_when_a_new_job_is_created(client, monkeypatch):
    headers = auth_headers(client)
    mock_ai(monkeypatch)

    with db_session() as session:
        user_id = session.query(User).filter_by(email=TEST_EMAIL).one().id
        now = web_app._utcnow()
        session.add(
            ProcessingJob(
                user_id=user_id,
                source_filename="verlopen.xlsx",
                output_filename="verlopen_bewerkt.xlsx",
                macro_filename="verlopen.bas",
                provider="OpenAI",
                model="example-model",
                xlsx_data=b"oud",
                bas_data=b"oud",
                expires_at=now - timedelta(hours=1),
            )
        )
        session.add(
            ProcessingJob(
                user_id=user_id,
                source_filename="actueel.xlsx",
                output_filename="actueel_bewerkt.xlsx",
                macro_filename="actueel.bas",
                provider="OpenAI",
                model="example-model",
                xlsx_data=b"nieuw",
                bas_data=b"nieuw",
                expires_at=now + timedelta(days=7),
            )
        )

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "test-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        headers=headers,
        content_type="multipart/form-data",
    )
    assert response.status_code == 200, response.get_data(as_text=True)
    assert "job_id" in response.get_json()

    with db_session() as session:
        remaining = {
            job.source_filename for job in session.query(ProcessingJob).all()
        }
    assert "verlopen.xlsx" not in remaining
    assert remaining == {"actueel.xlsx", "bedrijven.xlsx"}


# --- 8. Security headers & CORS ------------------------------------------------


def test_security_headers_are_set_on_responses(client):
    response = client.get("/api/providers")
    assert response.status_code == 200
    assert (
        response.headers["Strict-Transport-Security"]
        == "max-age=31536000; includeSubDomains"
    )
    assert response.headers["X-Frame-Options"] == "DENY"
    assert response.headers["Access-Control-Allow-Origin"] == "*"


def test_cors_allows_comma_separated_origin_list(client, monkeypatch):
    monkeypatch.setenv(
        "CORS_ALLOW_ORIGINS",
        "https://excel-sorteren-production.up.railway.app, https://example.com",
    )
    response = client.get(
        "/api/providers", headers={"Origin": "https://example.com"}
    )
    assert response.headers["Access-Control-Allow-Origin"] == "https://example.com"

    denied = client.get(
        "/api/providers", headers={"Origin": "https://evil.example"}
    )
    assert "Access-Control-Allow-Origin" not in denied.headers
