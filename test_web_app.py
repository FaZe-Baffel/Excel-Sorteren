import io
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import web_app
from main import request_vba_module, validate_vba_module


VBA_MODULE = (
    'Attribute VB_Name = "ExcelSorterenAutomatisering"\r\n'
    "Option Explicit\r\n"
    "Public Sub VoegNieuwBedrijfToe()\r\n"
    "End Sub\r\n"
    "Public Sub RegistreerContactmoment()\r\n"
    "End Sub\r\n"
)


class WebAppTests(unittest.TestCase):
    def setUp(self):
        web_app.app.config.update(TESTING=True)
        web_app.results.clear()
        self.client = web_app.app.test_client()

    def make_source(self):
        workbook = Workbook()
        workbook.active.append(["Bedrijfsnaam"])
        workbook.active.append(["Acme"])
        output = io.BytesIO()
        workbook.save(output)
        output.seek(0)
        return output

    def test_homepage_allows_figma_embedding_without_exposing_provider_keys(self):
        response = self.client.get("/")

        self.assertEqual(response.status_code, 200)
        self.assertIn("frame-ancestors 'self' https://www.figma.com", response.headers["Content-Security-Policy"])
        # Zonder static_frontend/ serveert de app een fallbackpagina zonder providerinstellingen.
        self.assertIn(b"Frontend build ontbreekt", response.data)
        self.assertNotIn(b"OPENAI_API_KEY", response.data)

    def test_process_requires_xlsx_upload(self):
        missing = self.client.post("/api/process", data={})
        unsupported = self.client.post(
            "/api/process",
            data={
                "provider": "OpenAI",
                "file": (io.BytesIO(b"not an excel file"), "source.csv"),
            },
        )
        malformed = self.client.post(
            "/api/process",
            data={
                "provider": "OpenAI",
                "file": (io.BytesIO(b"not an excel file"), "source.xlsx"),
            },
        )

        self.assertEqual(missing.status_code, 400)
        self.assertEqual(unsupported.status_code, 400)
        # .xlsx-naam zonder geldige ZIP/XLSX-magic bytes wordt geweigerd.
        self.assertEqual(malformed.status_code, 400)
        self.assertIn("error", malformed.get_json())

    @patch("web_app.request_vba_module", return_value=VBA_MODULE)
    @patch("web_app.request_transform")
    def test_process_returns_preview_code_and_temporary_download(
        self, transform, generate_vba
    ):
        workbook = Workbook()
        workbook.active.title = "Bedrijven"
        workbook.active.append(["Klantnummer", "Bedrijfsnaam"])
        workbook.active.append([10001, "Acme"])
        transform.return_value = (workbook, "def extract_tables(df):\n    return {}")

        response = self.client.post(
            "/api/process",
            data={
                "provider": "OpenAI",
                "api_key": "test-key",
                "base_url": "https://api.example.test/v1",
                "model": "example-model",
                "context_rows": "2",
                "file": (self.make_source(), "bedrijven.xlsx"),
            },
            content_type="multipart/form-data",
        )

        self.assertEqual(response.status_code, 200, response.get_data(as_text=True))
        payload = response.get_json()
        self.assertIn("Bedrijven", payload["preview"])
        self.assertIn("extract_tables", payload["code"])
        self.assertIn("VoegNieuwBedrijfToe", payload["macro_code"])
        self.assertIn("VoegNieuwBedrijfToe", "\n".join(payload["macro_instructions"]))
        self.assertEqual(payload["filename"], "bedrijven_bewerkt.xlsx")
        self.assertEqual(payload["macro_filename"], "bedrijven_macros.bas")
        self.assertEqual(transform.call_args.args[1:4], ("", "test-key", "https://api.example.test/v1"))
        self.assertEqual(transform.call_args.kwargs["context_rows"], 2)
        generate_vba.assert_called_once_with(
            "test-key",
            "https://api.example.test/v1",
            "example-model",
            provider="OpenAI",
            custom_instructions=None,
        )

        download = self.client.get(payload["download_url"])
        self.assertEqual(download.status_code, 200)
        self.assertEqual(download.headers["Content-Disposition"], 'attachment; filename=bedrijven_bewerkt.xlsx')
        saved = load_workbook(io.BytesIO(download.data), data_only=True)
        self.assertEqual(saved.active["A2"].value, 10001)

        macro = self.client.get(payload["macro_download_url"])
        self.assertEqual(macro.status_code, 200)
        self.assertEqual(
            macro.headers["Content-Disposition"],
            'attachment; filename=bedrijven_macros.bas',
        )
        self.assertEqual(macro.data.decode("ascii"), VBA_MODULE)
        self.assertEqual(self.client.get(payload["download_url"]).status_code, 200)

    def test_vba_generation_is_schema_only_and_rejects_unsafe_or_extra_procedures(self):
        source = (
            "Option Explicit\n"
            "Public Sub VoegNieuwBedrijfToe()\n"
            "End Sub\n"
            "Public Sub RegistreerContactmoment()\n"
            "End Sub"
        )
        with patch("main.OpenAI"), patch(
            "main._stream_generated_code", return_value=source
        ) as generate:
            module = request_vba_module(
                "test-key",
                "https://api.example.test/v1",
                "example-model",
            )

        self.assertIn('Attribute VB_Name = "ExcelSorterenAutomatisering"', module)
        messages = generate.call_args.args[2]
        self.assertIn("tblBedrijven", messages[0]["content"])
        self.assertNotIn("Bedrijfsnaam uit upload", str(messages))
        with self.assertRaisesRegex(ValueError, "niet-toegestane"):
            validate_vba_module(source.replace("End Sub", "Shell \"cmd\"\nEnd Sub", 1))
        with self.assertRaisesRegex(ValueError, "precies"):
            validate_vba_module(source + "\nPrivate Sub Extra()\nEnd Sub")
        with self.assertRaisesRegex(ValueError, "invoerargumenten"):
            validate_vba_module(
                source.replace(
                    "Public Sub VoegNieuwBedrijfToe()",
                    "Public Sub VoegNieuwBedrijfToe(ByVal value As String)",
                )
            )


if __name__ == "__main__":
    unittest.main()
