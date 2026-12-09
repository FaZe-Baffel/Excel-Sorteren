"""Tests voor het optionele custom_instructions-veld in de AI-promptopbouw."""

from unittest.mock import patch

import pandas as pd

import main
from test_main import extraction_code

VBA_SOURCE = (
    "Option Explicit\n"
    "Public Sub VoegNieuwBedrijfToe()\n"
    "End Sub\n"
    "Public Sub RegistreerContactmoment()\n"
    "End Sub\n"
)


def _transform_messages(custom_instructions=None):
    with patch("main.OpenAI"), patch(
        "main._stream_generated_code", return_value=extraction_code()
    ) as generate:
        main.request_transform(
            pd.DataFrame({"bron": ["Acme"]}),
            "",
            "test-key",
            "https://api.example.com/v1",
            "test-model",
            custom_instructions=custom_instructions,
        )
    return generate.call_args.args[2]


def _vba_messages(custom_instructions=None):
    with patch("main.OpenAI"), patch(
        "main._stream_generated_code", return_value=VBA_SOURCE
    ) as generate:
        main.request_vba_module(
            "test-key",
            "https://api.example.com/v1",
            "test-model",
            custom_instructions=custom_instructions,
        )
    return generate.call_args.args[2]


def test_request_transform_appends_custom_instructions_to_system_prompt():
    messages = _transform_messages("Negeer rijen met status Gestopt")

    system_message = messages[0]["content"]
    assert "Aanvullende gebruikersinstructies" in system_message
    assert "Negeer rijen met status Gestopt" in system_message
    assert "houd je nog steeds strikt aan het vaste 6-tabbladen schema" in system_message
    # De sectie staat onderaan de system-prompt, na de vaste schema-instructies.
    assert system_message.index(
        "Aanvullende gebruikersinstructies"
    ) > system_message.index("extract_tables(df)")
    # De user message blijft ongewijzigd.
    assert "Negeer rijen" not in messages[1]["content"]


def test_request_transform_without_custom_instructions_keeps_prompt_unchanged():
    default_messages = _transform_messages()
    explicit_none_messages = _transform_messages(None)

    system_message = default_messages[0]["content"]
    assert "Aanvullende gebruikersinstructies" not in system_message
    assert explicit_none_messages[0]["content"] == system_message
    assert explicit_none_messages[1]["content"] == default_messages[1]["content"]


def test_request_vba_module_appends_custom_instructions_as_guarded_section():
    messages = _vba_messages("Alleen rijen met status Actief meenemen")

    system_message = messages[0]["content"]
    assert "Additional user instructions" in system_message
    assert "Alleen rijen met status Actief meenemen" in system_message
    assert "still strictly follow every rule" in system_message
    assert "VoegNieuwBedrijfToe" in system_message


def test_request_vba_module_without_custom_instructions_keeps_prompt_unchanged():
    messages = _vba_messages()

    assert "Additional user instructions" not in messages[0]["content"]
