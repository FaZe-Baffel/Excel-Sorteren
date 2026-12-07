import io
from unittest.mock import Mock

import pytest
from openai import OpenAIError
from openpyxl import Workbook, load_workbook

import web_app


VBA_MODULE = (
    'Attribute VB_Name = "ExcelSorterenAutomatisering"\r\n'
    "Option Explicit\r\n"
    "Public Sub VoegNieuwBedrijfToe()\r\n"
    "End Sub\r\n"
    "Public Sub RegistreerContactmoment()\r\n"
    "End Sub\r\n"
)


@pytest.fixture(autouse=True)
def clear_results():
    web_app.app.config.update(TESTING=True)
    web_app.results.clear()
    yield
    web_app.results.clear()


@pytest.fixture
def client():
    return web_app.app.test_client()


def make_source_workbook():
    workbook = Workbook()
    workbook.active.append(["Bedrijfsnaam"])
    workbook.active.append(["Acme"])
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def test_providers_only_returns_public_defaults_and_respects_cloud_mode(
    client, monkeypatch
):
    monkeypatch.setenv("OPENAI_API_KEY", "never-return-this")
    monkeypatch.setenv("OPENAI_BASE_URL", "https://api.example.test/v1")
    monkeypatch.setenv("OPENAI_MODEL", "public-model")
    monkeypatch.setenv("CLOUD_MODE", "true")

    response = client.get("/api/providers")

    providers = response.get_json()["providers"]
    assert response.status_code == 200
    assert providers["OpenAI"] == {
        "url": "https://api.example.test/v1",
        "model": "public-model",
    }
    assert set(providers["OpenAI"]) == {"url", "model"}
    assert "Ollama (lokaal)" not in providers
    assert "never-return-this" not in response.get_data(as_text=True)
    assert "api_key" not in response.get_data(as_text=True)


def test_test_key_calls_openai_with_byok_values_and_one_token(client, monkeypatch):
    openai_client = Mock()
    openai_factory = Mock(return_value=openai_client)
    monkeypatch.setattr(web_app, "OpenAI", openai_factory)
    monkeypatch.setattr(web_app, "validate_api_base_url", Mock())

    response = client.post(
        "/api/test-key",
        json={
            "provider": "OpenAI",
            "api_key": "user-supplied-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
        },
    )

    assert response.status_code == 200
    assert response.get_json() == {"valid": True}
    openai_factory.assert_called_once_with(
        api_key="user-supplied-key",
        base_url="https://api.example.test/v1",
        timeout=30.0,
    )
    openai_client.chat.completions.create.assert_called_once_with(
        model="example-model",
        messages=[{"role": "user", "content": "Reply with OK."}],
        max_tokens=1,
    )


@pytest.mark.parametrize(
    ("payload", "expected_status"),
    [
        (None, 400),
        ({"provider": "unknown"}, 400),
        (
            {
                "provider": "OpenAI",
                "api_key": "key",
                "base_url": "http://api.example.test/v1",
                "model": "model",
            },
            400,
        ),
        (
            {
                "provider": "OpenAI",
                "api_key": "key",
                "base_url": "https://user:password@api.example.test/v1",
                "model": "model",
            },
            400,
        ),
    ],
)
def test_test_key_rejects_invalid_input_and_urls(
    client, monkeypatch, payload, expected_status
):
    openai_factory = Mock()
    monkeypatch.setattr(web_app, "OpenAI", openai_factory)

    response = client.post("/api/test-key", json=payload)

    assert response.status_code == expected_status
    assert "error" in response.get_json()
    openai_factory.assert_not_called()


def test_test_key_hides_provider_errors_and_secrets(client, monkeypatch):
    openai_client = Mock()
    openai_client.chat.completions.create.side_effect = OpenAIError(
        "upstream echoed sensitive-user-key"
    )
    monkeypatch.setattr(web_app, "OpenAI", Mock(return_value=openai_client))
    monkeypatch.setattr(web_app, "validate_api_base_url", Mock())

    response = client.post(
        "/api/test-key",
        json={
            "provider": "OpenAI",
            "api_key": "sensitive-user-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
        },
    )

    assert response.status_code == 422
    assert "sensitive-user-key" not in response.get_data(as_text=True)


def test_api_process_preflight_and_errors_have_configured_cors_headers(
    client, monkeypatch
):
    monkeypatch.setenv(
        "CORS_ALLOW_ORIGINS", "https://figma.example, http://localhost:3000"
    )
    headers = {
        "Origin": "https://figma.example",
        "Access-Control-Request-Method": "POST",
        "Access-Control-Request-Headers": "Content-Type",
    }

    preflight = client.options("/api/process", headers=headers)
    response = client.post("/api/process", headers={"Origin": headers["Origin"]})

    for result in (preflight, response):
        assert result.headers["Access-Control-Allow-Origin"] == "https://figma.example"
        assert result.headers["Access-Control-Allow-Methods"] == "GET, POST, OPTIONS"
        assert result.headers["Access-Control-Allow-Headers"] == "Content-Type"
    assert preflight.status_code == 204
    assert response.status_code == 400


def test_process_returns_absolute_download_urls_and_serves_both_artifacts(
    client, monkeypatch
):
    workbook = Workbook()
    workbook.active.title = "Bedrijven"
    workbook.active.append(["Klantnummer", "Bedrijfsnaam"])
    workbook.active.append([10001, "Acme"])
    monkeypatch.setattr(
        web_app,
        "request_transform",
        Mock(return_value=(workbook, "def extract_tables(df):\n    return {}")),
    )
    monkeypatch.setattr(web_app, "request_vba_module", Mock(return_value=VBA_MODULE))

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": "test-key",
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        headers={
            "X-Forwarded-Host": "backend.example.test",
            "X-Forwarded-Proto": "https",
        },
        content_type="multipart/form-data",
    )

    assert response.status_code == 200, response.get_data(as_text=True)
    payload = response.get_json()
    assert payload["download_url"].startswith("/api/download/")
    assert payload["macro_download_url"].startswith("/api/download/")
    assert payload["download_absolute_url"].startswith(
        "https://backend.example.test/api/download/"
    )
    assert payload["macro_download_absolute_url"].startswith(
        "https://backend.example.test/api/download/"
    )

    workbook_download = client.get(payload["download_absolute_url"])
    assert workbook_download.status_code == 200
    saved_workbook = load_workbook(io.BytesIO(workbook_download.data), data_only=True)
    assert saved_workbook["Bedrijven"]["A2"].value == 10001

    macro_download = client.get(payload["macro_download_absolute_url"])
    assert macro_download.status_code == 200
    assert macro_download.headers["Content-Disposition"].endswith(
        'filename=bedrijven_macros.bas'
    )
    assert macro_download.data.decode("ascii") == VBA_MODULE


def test_process_does_not_log_or_return_api_key_in_provider_errors(
    client, monkeypatch, caplog
):
    secret = "process-sensitive-key"
    monkeypatch.setattr(
        web_app,
        "request_transform",
        Mock(side_effect=OpenAIError(f"provider echoed {secret}")),
    )
    caplog.set_level("INFO", logger="web_app")

    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "api_key": secret,
            "base_url": "https://api.example.test/v1",
            "model": "example-model",
            "file": (make_source_workbook(), "bedrijven.xlsx"),
        },
        content_type="multipart/form-data",
    )

    assert response.status_code == 422
    assert secret not in response.get_data(as_text=True)
    assert secret not in caplog.text
