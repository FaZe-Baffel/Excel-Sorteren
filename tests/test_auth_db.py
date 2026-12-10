import io
import os
from datetime import datetime, timedelta
from unittest.mock import Mock

import jwt as pyjwt
import pytest
from openpyxl import Workbook, load_workbook

import web_app
from web_app import (
    Base,
    ProcessingJob,
    User,
    UserConfig,
    app,
    db_session,
    decrypt_api_key,
    encrypt_api_key,
    engine,
)

VBA_MODULE = (
    'Attribute VB_Name = "ExcelSorterenAutomatisering"\r\n'
    "Option Explicit\r\n"
    "Public Sub VoegNieuwBedrijfToe()\r\n"
    "End Sub\r\n"
    "Public Sub RegistreerContactmoment()\r\n"
    "End Sub\r\n"
)

TEST_EMAIL = "gebruiker@example.com"
TEST_PASSWORD = "geheim-wachtwoord-1"
STORED_API_KEY = "sk-opgeslagen-geheime-sleutel-1234"


@pytest.fixture(autouse=True)
def fresh_state():
    Base.metadata.drop_all(engine)
    Base.metadata.create_all(engine)
    web_app.results.clear()
    yield
    web_app.results.clear()


@pytest.fixture
def client():
    app.config.update(TESTING=True)
    return app.test_client()


def make_source_workbook():
    workbook = Workbook()
    workbook.active.append(["Bedrijfsnaam"])
    workbook.active.append(["Acme"])
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def make_result_workbook():
    workbook = Workbook()
    workbook.active.title = "Bedrijven"
    workbook.active.append(["Klantnummer", "Bedrijfsnaam"])
    workbook.active.append([10001, "Acme"])
    return workbook


def register(client, email=TEST_EMAIL, password=TEST_PASSWORD):
    return client.post("/api/auth/register", json={"email": email, "password": password})


def auth_headers(client, email=TEST_EMAIL, password=TEST_PASSWORD):
    response = register(client, email=email, password=password)
    assert response.status_code == 201, response.get_data(as_text=True)
    token = response.get_json()["token"]
    return {"Authorization": f"Bearer {token}"}


def put_config(client, headers, api_key=STORED_API_KEY):
    return client.put(
        "/api/user/config",
        json={
            "provider": "OpenAI",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "api_key": api_key,
        },
        headers=headers,
    )


def mock_ai(monkeypatch):
    transform = Mock(
        return_value=(make_result_workbook(), "def extract_tables(df):\n    return {}")
    )
    vba = Mock(return_value=VBA_MODULE)
    monkeypatch.setattr(web_app, "request_transform", transform)
    monkeypatch.setattr(web_app, "request_vba_module", vba)
    return transform, vba


def add_job(session, user_id, minutes_ago=0, expired=False, source="bestand.xlsx"):
    now = web_app._utcnow()
    session.add(
        ProcessingJob(
            user_id=user_id,
            source_filename=source,
            output_filename="uitvoer.xlsx",
            macro_filename="uitvoer.bas",
            provider="OpenAI",
            model="example-model",
            xlsx_data=b"xlsx-bytes",
            bas_data=b"bas-bytes",
            expires_at=now - timedelta(hours=1) if expired else now + timedelta(days=7),
            created_at=now - timedelta(minutes=minutes_ago),
        )
    )
    session.flush()


def test_register_returns_jwt_and_user_data(client):
    response = register(client)

    assert response.status_code == 201
    payload = response.get_json()
    assert payload["token_type"] == "Bearer"
    assert payload["user"]["email"] == TEST_EMAIL
    assert payload["user"]["id"]
    assert payload["user"]["created_at"]
    assert TEST_PASSWORD not in response.get_data(as_text=True)
    assert "password_hash" not in response.get_data(as_text=True)

    decoded = pyjwt.decode(
        payload["token"], os.environ["JWT_SECRET"], algorithms=["HS256"]
    )
    assert decoded["sub"] == str(payload["user"]["id"])
    assert decoded["email"] == TEST_EMAIL

    with db_session() as session:
        user = session.query(User).filter_by(email=TEST_EMAIL).one()
        assert user.password_hash != TEST_PASSWORD
        assert user.password_hash.startswith(("scrypt:", "pbkdf2:"))


def test_register_validates_input_and_rejects_duplicate_email(client):
    assert register(client, email="geen-e-mailadres").status_code == 400
    assert register(client, password="kort").status_code == 400
    assert client.post("/api/auth/register", data="geen json").status_code == 400

    assert register(client).status_code == 201
    duplicate = register(client)
    assert duplicate.status_code == 409


def test_login_returns_token_and_rejects_wrong_credentials(client):
    register(client)

    ok = client.post(
        "/api/auth/login", json={"email": TEST_EMAIL, "password": TEST_PASSWORD}
    )
    assert ok.status_code == 200
    assert ok.get_json()["token"]
    assert ok.get_json()["user"]["email"] == TEST_EMAIL

    wrong_password = client.post(
        "/api/auth/login", json={"email": TEST_EMAIL, "password": "fout-wachtwoord"}
    )
    assert wrong_password.status_code == 401
    unknown_email = client.post(
        "/api/auth/login", json={"email": "ander@example.com", "password": TEST_PASSWORD}
    )
    assert unknown_email.status_code == 401


def test_api_key_encryption_roundtrip_uses_fernet():
    blob = encrypt_api_key("sk-test-1234")

    assert blob != "sk-test-1234".encode()
    assert blob.startswith(b"gAAAAA")
    assert decrypt_api_key(blob) == "sk-test-1234"


def test_config_roundtrip_stores_key_encrypted_and_never_exposes_plaintext(client):
    headers = auth_headers(client)

    response = put_config(client, headers)
    assert response.status_code == 200, response.get_data(as_text=True)
    payload = response.get_json()
    assert payload["has_key"] is True
    assert payload["key_hint"] == STORED_API_KEY[-4:]
    assert payload["provider"] == "OpenAI"
    assert payload["base_url"] == "https://api.example.test/v1"
    assert payload["model"] == "example-model"
    assert STORED_API_KEY not in response.get_data(as_text=True)
    assert "encrypted_api_key" not in payload

    with db_session() as session:
        config = session.query(UserConfig).one()
        assert config.user.email == TEST_EMAIL
        assert bytes(config.encrypted_api_key) != STORED_API_KEY.encode()
        assert bytes(config.encrypted_api_key).startswith(b"gAAAAA")
        assert decrypt_api_key(config.encrypted_api_key) == STORED_API_KEY
        assert config.key_hint == STORED_API_KEY[-4:]

    fetched = client.get("/api/user/config", headers=headers)
    assert fetched.status_code == 200
    fetched_payload = fetched.get_json()
    assert fetched_payload["has_key"] is True
    assert fetched_payload["key_hint"] == STORED_API_KEY[-4:]
    assert "encrypted_api_key" not in fetched_payload
    assert "api_key" not in fetched_payload
    assert STORED_API_KEY not in fetched.get_data(as_text=True)


def test_config_without_saved_key_reports_has_key_false(client):
    headers = auth_headers(client)

    response = client.get("/api/user/config", headers=headers)

    assert response.status_code == 200
    assert response.get_json() == {"has_key": False}


def test_user_endpoints_require_authentication(client):
    assert client.get("/api/user/config").status_code == 401
    assert client.put("/api/user/config", json={}).status_code == 401
    assert client.get("/api/user/history").status_code == 401

    garbage = client.get("/api/user/history", headers={"Authorization": "Bearer onzin"})
    assert garbage.status_code == 401


def test_put_config_validates_input(client):
    headers = auth_headers(client)

    assert put_config(client, headers, api_key="").status_code == 400
    invalid_url = client.put(
        "/api/user/config",
        json={
            "provider": "OpenAI",
            "base_url": "http://api.example.test/v1",
            "model": "example-model",
            "api_key": "sk-x",
        },
        headers=headers,
    )
    assert invalid_url.status_code == 400
    unknown_provider = client.put(
        "/api/user/config",
        json={
            "provider": "Onbekend",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "api_key": "sk-x",
        },
        headers=headers,
    )
    assert unknown_provider.status_code == 400


def test_process_uses_stored_encrypted_key_and_saves_history(client, monkeypatch):
    headers = auth_headers(client)
    assert put_config(client, headers).status_code == 200
    transform, vba = mock_ai(monkeypatch)

    response = client.post(
        "/api/process",
        data={"file": (make_source_workbook(), "bedrijven.xlsx")},
        headers=headers,
        content_type="multipart/form-data",
    )

    assert response.status_code == 200, response.get_data(as_text=True)
    payload = response.get_json()
    assert transform.call_args.args[2] == STORED_API_KEY
    assert transform.call_args.args[3] == "https://api.example.test/v1"
    assert transform.call_args.args[4] == "example-model"
    assert transform.call_args.kwargs["provider"] == "OpenAI"
    assert vba.call_args.args[0] == STORED_API_KEY
    assert "job_id" in payload

    history = client.get("/api/user/history", headers=headers)
    assert history.status_code == 200
    jobs = history.get_json()["jobs"]
    assert len(jobs) == 1
    job = jobs[0]
    assert job["id"] == payload["job_id"]
    assert job["source_filename"] == "bedrijven.xlsx"
    assert job["output_filename"] == "bedrijven_bewerkt.xlsx"
    assert job["macro_filename"] == "bedrijven_macros.bas"
    assert job["provider"] == "OpenAI"
    assert job["model"] == "example-model"
    assert job["download_url"] == f"/api/jobs/{job['id']}/download?artifact=workbook"
    assert job["macro_download_url"] == f"/api/jobs/{job['id']}/download?artifact=macro"

    expires_at = datetime.fromisoformat(job["expires_at"])
    assert timedelta(days=6) < expires_at - web_app._utcnow() <= timedelta(days=7)

    with db_session() as session:
        stored = session.query(ProcessingJob).one()
        assert stored.user.email == TEST_EMAIL
        assert stored.xlsx_data
        assert bytes(stored.bas_data).decode("ascii") == VBA_MODULE

    workbook_download = client.get(job["download_url"], headers=headers)
    assert workbook_download.status_code == 200
    saved_workbook = load_workbook(io.BytesIO(workbook_download.data), data_only=True)
    assert saved_workbook["Bedrijven"]["A2"].value == 10001

    macro_download = client.get(job["macro_download_url"], headers=headers)
    assert macro_download.status_code == 200
    assert macro_download.data.decode("ascii") == VBA_MODULE


def test_process_prefers_api_key_from_form_over_stored_key(client, monkeypatch):
    headers = auth_headers(client)
    assert put_config(client, headers).status_code == 200
    transform, _vba = mock_ai(monkeypatch)

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "formulier-key-9999",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        headers=headers,
        content_type="multipart/form-data",
    )

    assert response.status_code == 200, response.get_data(as_text=True)
    assert transform.call_args.args[2] == "formulier-key-9999"


def test_guest_process_is_not_saved_to_history(client, monkeypatch):
    _transform, _vba = mock_ai(monkeypatch)

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "gast-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        content_type="multipart/form-data",
    )

    assert response.status_code == 200, response.get_data(as_text=True)
    assert "job_id" not in response.get_json()
    with db_session() as session:
        assert session.query(ProcessingJob).count() == 0


def test_history_returns_latest_10_non_expired_jobs_of_logged_in_user(client):
    headers = auth_headers(client)
    auth_headers(client, email="tweede@example.com")

    with db_session() as session:
        user_id = session.query(User).filter_by(email=TEST_EMAIL).one().id
        other_id = session.query(User).filter_by(email="tweede@example.com").one().id
        for i in range(12):
            add_job(session, user_id, minutes_ago=i, source=f"bestand-{i}.xlsx")
        add_job(session, user_id, minutes_ago=100, expired=True, source="verlopen.xlsx")
        add_job(session, other_id, minutes_ago=1, source="ander-gebruiker.xlsx")

    response = client.get("/api/user/history", headers=headers)

    assert response.status_code == 200
    jobs = response.get_json()["jobs"]
    assert len(jobs) == 10
    assert jobs[0]["source_filename"] == "bestand-0.xlsx"
    assert jobs[-1]["source_filename"] == "bestand-9.xlsx"
    filenames = {job["source_filename"] for job in jobs}
    assert "verlopen.xlsx" not in filenames
    assert "ander-gebruiker.xlsx" not in filenames
    for job in jobs:
        assert job["download_url"] == f"/api/jobs/{job['id']}/download?artifact=workbook"
        assert job["macro_download_url"] == f"/api/jobs/{job['id']}/download?artifact=macro"


def test_job_download_checks_authentication_ownership_and_expiry(client):
    headers = auth_headers(client)
    other_headers = auth_headers(client, email="tweede@example.com")

    with db_session() as session:
        user_id = session.query(User).filter_by(email=TEST_EMAIL).one().id
        add_job(session, user_id, source="eigen.xlsx")
        job_id = (
            session.query(ProcessingJob).filter_by(source_filename="eigen.xlsx").one().id
        )
        add_job(session, user_id, expired=True, source="verlopen.xlsx")
        expired_id = (
            session.query(ProcessingJob)
            .filter_by(source_filename="verlopen.xlsx")
            .one()
            .id
        )

    assert client.get(f"/api/jobs/{job_id}/download").status_code == 401
    assert (
        client.get(f"/api/jobs/{job_id}/download", headers=other_headers).status_code
        == 404
    )
    assert (
        client.get(f"/api/jobs/{expired_id}/download", headers=headers).status_code
        == 404
    )

    workbook = client.get(f"/api/jobs/{job_id}/download", headers=headers)
    assert workbook.status_code == 200
    assert workbook.data == b"xlsx-bytes"
    assert workbook.headers["Content-Disposition"].endswith('filename=uitvoer.xlsx')

    macro = client.get(
        f"/api/jobs/{job_id}/download?artifact=macro", headers=headers
    )
    assert macro.status_code == 200
    assert macro.data == b"bas-bytes"
    assert macro.headers["Content-Disposition"].endswith('filename=uitvoer.bas')


def test_process_forwards_custom_instructions_to_ai_and_truncates(client, monkeypatch):
    transform, vba = mock_ai(monkeypatch)
    instructions = "Negeer rijen met status Gestopt. " + "x" * 6200

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "test-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "custom_instructions": f"  {instructions}  ",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        content_type="multipart/form-data",
    )

    assert response.status_code == 200, response.get_data(as_text=True)
    expected = instructions.strip()[:6000]
    assert len(expected) == 6000
    assert transform.call_args.kwargs["custom_instructions"] == expected
    assert vba.call_args.kwargs["custom_instructions"] == expected


def test_process_without_custom_instructions_passes_none(client, monkeypatch):
    transform, vba = mock_ai(monkeypatch)

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "test-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        content_type="multipart/form-data",
    )

    assert response.status_code == 200, response.get_data(as_text=True)
    assert transform.call_args.kwargs["custom_instructions"] is None
    assert vba.call_args.kwargs["custom_instructions"] is None


def test_process_saves_custom_instructions_in_history(client, monkeypatch):
    headers = auth_headers(client)
    _transform, _vba = mock_ai(monkeypatch)

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "test-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "custom_instructions": "Koppel kolom X aan Opmerkingen",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        headers=headers,
        content_type="multipart/form-data",
    )

    assert response.status_code == 200, response.get_data(as_text=True)
    history = client.get("/api/user/history", headers=headers)
    jobs = history.get_json()["jobs"]
    assert len(jobs) == 1
    assert jobs[0]["custom_instructions"] == "Koppel kolom X aan Opmerkingen"

    with db_session() as session:
        stored = session.query(ProcessingJob).one()
        assert stored.custom_instructions == "Koppel kolom X aan Opmerkingen"
