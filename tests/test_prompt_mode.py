import io
from unittest.mock import patch

import pandas as pd
import pytest
from openpyxl import Workbook

import web_app
from main import WORKSHEET_ORDER, request_transform
from test_main import extraction_code, stream_chunks

CUSTOM_CODE = (
    "def extract_tables(df):\n"
    "    return {\n"
    "        \"Overzicht\": pd.DataFrame({\"Plaats\": [\"Enkhuizen\"], \"Aantal bedrijven\": [3]}),\n"
    "    }\n"
)


def make_source():
    workbook = Workbook()
    workbook.active.append(["Bedrijfsnaam"])
    workbook.active.append(["Acme"])
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


@pytest.fixture
def client():
    web_app.app.config.update(TESTING=True)
    web_app.results.clear()
    yield web_app.app.test_client()
    web_app.results.clear()


def test_recommended_mode_keeps_crm_schema_by_default():
    with patch("main.OpenAI") as openai:
        openai.return_value.chat.completions.create.return_value = stream_chunks(
            extraction_code()
        )
        workbook, _code = request_transform(
            pd.DataFrame({"bron": ["Acme"]}),
            "",
            "test-key",
            "https://api.example.com/v1",
            "test-model",
        )
    request = openai.return_value.chat.completions.create.call_args.kwargs
    system_message = request["messages"][0]["content"]
    assert "Bedrijven" in system_message
    assert "'Contactmomenten'" in system_message
    assert workbook.sheetnames == list(WORKSHEET_ORDER)


def test_custom_only_without_instructions_is_rejected():
    with pytest.raises(ValueError, match="Vul een eigen prompt in"):
        request_transform(
            pd.DataFrame({"bron": ["Acme"]}),
            "",
            "test-key",
            "https://api.example.com/v1",
            "test-model",
            prompt_mode="custom_only",
            custom_instructions="  ",
        )


def test_custom_only_uses_generic_prompt_and_builds_dynamic_workbook():
    with patch("main.OpenAI") as openai:
        openai.return_value.chat.completions.create.return_value = stream_chunks(CUSTOM_CODE)
        workbook, code = request_transform(
            pd.DataFrame({"bron": ["Acme"]}),
            "",
            "test-key",
            "https://api.example.com/v1",
            "test-model",
            prompt_mode="custom_only",
            custom_instructions="Maak een tabblad Overzicht per plaats.",
        )
    request = openai.return_value.chat.completions.create.call_args.kwargs
    system_message = request["messages"][0]["content"]
    assert "Maak een tabblad Overzicht per plaats." in system_message
    assert "Bedrijven" not in system_message
    assert "'Contactmomenten'" not in system_message
    assert code.strip() == CUSTOM_CODE.strip()
    assert workbook.sheetnames == ["Overzicht"]
    sheet = workbook["Overzicht"]
    assert sheet["A1"].value == "Plaats"
    assert sheet["B1"].value == "Aantal bedrijven"
    assert sheet["A2"].value == "Enkhuizen"
    assert sheet["B2"].value == 3
    assert sheet.freeze_panes == "A2"


def test_api_custom_only_without_instructions_returns_400(client):
    response = client.post(
        "/api/process",
        data={
            "provider": "OpenAI",
            "prompt_mode": "custom_only",
            "file": (make_source(), "bedrijven.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert response.status_code == 400
    assert response.get_json() == {
        "error": "Vul een eigen prompt in wanneer je kiest voor 'Volledig eigen prompt'."
    }


def test_api_passes_prompt_mode_to_transform_and_skips_crm_macros(client):
    workbook = Workbook()
    workbook.active.title = "Overzicht"
    workbook.active.append(["Plaats"])
    workbook.active.append(["Enkhuizen"])
    with patch("web_app.request_transform") as transform, patch(
        "web_app.request_vba_module"
    ) as vba:
        transform.return_value = (workbook, "def extract_tables(df):\n    return {}")
        response = client.post(
            "/api/process",
            data={
                "provider": "OpenAI",
                "api_key": "test-key",
                "base_url": "https://api.example.test/v1",
                "model": "example-model",
                "prompt_mode": "custom_only",
                "custom_instructions": "Maak een overzicht per plaats.",
                "file": (make_source(), "bedrijven.xlsx"),
            },
            content_type="multipart/form-data",
        )
    assert response.status_code == 200, response.get_data(as_text=True)
    assert transform.call_args.kwargs["prompt_mode"] == "custom_only"
    assert transform.call_args.kwargs["custom_instructions"] == "Maak een overzicht per plaats."
    vba.assert_not_called()
    payload = response.get_json()
    assert "CRM-macro" in payload["macro_code"]


def test_api_unknown_prompt_mode_falls_back_to_recommended(client):
    workbook = Workbook()
    workbook.active.title = "Bedrijven"
    workbook.active.append(["Klantnummer"])
    workbook.active.append([10001])
    with patch("web_app.request_transform") as transform, patch(
        "web_app.request_vba_module", return_value="Option Explicit\r\n"
    ):
        transform.return_value = (workbook, "code")
        response = client.post(
            "/api/process",
            data={
                "provider": "OpenAI",
                "api_key": "test-key",
                "base_url": "https://api.example.test/v1",
                "model": "example-model",
                "prompt_mode": "bogus",
                "file": (make_source(), "bedrijven.xlsx"),
            },
            content_type="multipart/form-data",
        )
    assert response.status_code == 200, response.get_data(as_text=True)
    assert transform.call_args.kwargs["prompt_mode"] == "recommended"
