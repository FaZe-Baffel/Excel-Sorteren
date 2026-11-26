import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pandas as pd
from openpyxl import Workbook, load_workbook

from main import (
    build_workbook,
    build_api_sample,
    load_source_dataframe,
    preview_workbook,
    parse_context_rows,
    request_transform,
    validate_api_base_url,
    validate_transform_code,
)


def stream_chunks(*contents, finish_reason=None):
    return [
        SimpleNamespace(
            choices=[
                SimpleNamespace(
                    delta=SimpleNamespace(content=content),
                    finish_reason=finish_reason if index == len(contents) - 1 else None,
                )
            ]
        )
        for index, content in enumerate(contents)
    ]


class TransformTests(unittest.TestCase):
    def test_load_source_dataframe_expands_headers_and_cleans_values(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "source.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.merge_cells("A1:B1")
            worksheet["A1"] = " Customer\xa0 Info "
            worksheet["A2"] = " Name "
            worksheet["B2"] = "Name"
            worksheet["C1"] = "Status"
            worksheet["C2"] = " Active "
            worksheet["D3"] = "this column has no name"
            worksheet["A3"] = " Ada\xa0  Lovelace "
            worksheet["B3"] = "  duplicate   header "
            worksheet["C3"] = "  In\xa0 Progress "
            workbook.save(source)
            workbook.close()

            frame = load_source_dataframe(source)

        self.assertEqual(
            list(frame.columns),
            ["Customer Info - Name", "Customer Info - Name_2", "Status - Active"],
        )
        self.assertEqual(
            frame.iloc[0].tolist(),
            ["Ada Lovelace", "duplicate header", "In Progress"],
        )

    def test_api_sample_contains_only_columns_and_first_three_rows(self):
        frame = pd.DataFrame({"name": ["Ada", "Lin", "Grace", "Private fourth row"]})
        sample = json.loads(build_api_sample(frame))

        self.assertEqual(sample["columns"], ["name"])
        self.assertEqual(
            sample["first_rows_non_empty"],
            [{"name": "Ada"}, {"name": "Lin"}, {"name": "Grace"}],
        )
        self.assertNotIn("Private fourth row", json.dumps(sample))

    def test_api_sample_respects_configured_context_rows(self):
        frame = pd.DataFrame({"name": ["Ada", "Lin", "Grace", "Fourth", "Private fifth"]})

        sample = json.loads(build_api_sample(frame, 4))

        self.assertEqual(
            sample["first_rows_non_empty"],
            [{"name": "Ada"}, {"name": "Lin"}, {"name": "Grace"}, {"name": "Fourth"}],
        )
        self.assertNotIn("Private fifth", json.dumps(sample))
        self.assertEqual(json.loads(build_api_sample(frame, 0))["first_rows_non_empty"], [])

    def test_api_sample_lists_wide_columns_once_and_omits_empty_values(self):
        frame = pd.DataFrame(
            {
                "column_a": ["value", None],
                "column_b": [None, "other"],
                "column_c": [float("nan"), float("nan")],
            }
        )

        sample = json.loads(build_api_sample(frame, 2))

        self.assertEqual(sample["columns"], ["column_a", "column_b", "column_c"])
        self.assertEqual(
            sample["first_rows_non_empty"],
            [{"column_a": "value"}, {"column_b": "other"}],
        )

    def test_context_rows_must_be_between_zero_and_one_thousand(self):
        self.assertEqual(parse_context_rows("0"), 0)
        self.assertEqual(parse_context_rows("1000"), 1000)
        for value in ("-1", "1001", "three", "1.5"):
            with self.subTest(value=value):
                with self.assertRaises(ValueError):
                    parse_context_rows(value)

    def test_ollama_allows_loopback_http_but_not_remote_http(self):
        validate_api_base_url("http://localhost:11434/v1", "Ollama (lokaal)")
        validate_api_base_url("http://127.0.0.1:11434/v1", "Ollama (lokaal)")
        with self.assertRaises(ValueError):
            validate_api_base_url("http://example.com/v1", "Ollama (lokaal)")
        with self.assertRaises(ValueError):
            validate_api_base_url("http://localhost/v1", "OpenAI")

    def test_request_transform_sends_selected_context_to_ollama(self):
        frame = pd.DataFrame({"name": ["Ada", "Lin", "Grace", "Private"]})
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.return_value = stream_chunks(
                "ws = wb.create_sheet('Data')\nws.append(list(df.columns))"
            )

            result, _ = request_transform(
                frame,
                "Verwijder lege rijen",
                "",
                "http://localhost:11434/v1",
                "llama3.2",
                provider="Ollama (lokaal)",
                context_rows=2,
            )

        client_call = openai.call_args.kwargs
        self.assertEqual(client_call["api_key"], "ollama")
        self.assertEqual(client_call["base_url"], "http://localhost:11434/v1")
        self.assertEqual(client_call["timeout"], 600.0)
        request = openai.return_value.chat.completions.create.call_args.kwargs
        self.assertTrue(request["stream"])
        self.assertEqual(request["max_tokens"], 16384)
        self.assertEqual(request["extra_body"], {"options": {"num_ctx": 16384}})
        sample_text = request["messages"][1]["content"].split("(JSON):\n", 1)[1]
        sample = json.loads(sample_text)
        self.assertEqual(sample["first_rows_non_empty"], [{"name": "Ada"}, {"name": "Lin"}])
        self.assertNotIn("Private", sample_text)
        self.assertEqual(result.sheetnames, ["Data"])
        self.assertEqual(result["Data"]["A1"].value, "name")

    def test_request_transform_retries_once_when_generated_code_has_syntax_error(self):
        frame = pd.DataFrame({"value": [1, None]})
        responses = [
            stream_chunks("ws = wb.create_sheet(", finish_reason=None),
            stream_chunks("ws = wb.create_sheet('Data')"),
        ]
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.side_effect = responses

            result, code = request_transform(
                frame,
                "Verwijder lege rijen",
                "test-key",
                "https://api.example.com/v1",
                "test-model",
            )

        self.assertEqual(result.sheetnames, ["Data"])
        self.assertEqual(code, "ws = wb.create_sheet('Data')")
        self.assertEqual(openai.return_value.chat.completions.create.call_count, 2)
        repair_messages = openai.return_value.chat.completions.create.call_args_list[1].kwargs[
            "messages"
        ]
        self.assertIn("Foutmelding:", repair_messages[-1]["content"])

    def test_request_transform_repairs_runtime_error_once(self):
        frame = pd.DataFrame({"name": ["Ada"]})
        responses = [
            stream_chunks(
                "ws = wb.create_sheet('Data')\n"
                "ws.append(42)"
            ),
            stream_chunks(
                "ws = wb.create_sheet('Data')\n"
                "ws.append(list(df.columns))\n"
                "for row in df.itertuples(index=False, name=None):\n"
                "    ws.append(list(row))"
            ),
        ]
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.side_effect = responses

            workbook, code = request_transform(
                frame,
                "Maak een werkblad",
                "test-key",
                "https://api.example.com/v1",
                "test-model",
            )

        self.assertEqual(openai.return_value.chat.completions.create.call_count, 2)
        self.assertEqual(workbook["Data"]["A2"].value, "Ada")
        repair_message = openai.return_value.chat.completions.create.call_args_list[1].kwargs[
            "messages"
        ][-1]["content"]
        self.assertIn("TypeError", repair_message)
        self.assertIn("Supplied value is <class 'int'>", repair_message)
        self.assertIn("ws.append(list(df.columns))", code)

    def test_request_transform_repairs_validator_block_once(self):
        responses = [
            stream_chunks("ws = wb.create_sheet('Data')\nopen('private.xlsx')"),
            stream_chunks("ws = wb.create_sheet('Data')"),
        ]
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.side_effect = responses

            workbook, _ = request_transform(
                pd.DataFrame({"name": ["Ada"]}),
                "Maak een werkblad",
                "test-key",
                "https://api.example.com/v1",
                "test-model",
            )

        self.assertEqual(openai.return_value.chat.completions.create.call_count, 2)
        self.assertEqual(workbook.sheetnames, ["Data"])
        repair_message = openai.return_value.chat.completions.create.call_args_list[1].kwargs[
            "messages"
        ][-1]["content"]
        self.assertIn("ValueError", repair_message)
        self.assertIn("open", repair_message)

    def test_cloud_stream_omits_provider_specific_output_limit(self):
        response = stream_chunks(
            "ws = wb.create_sheet('Data')\nws.append(list(df.columns))",
            finish_reason="stop",
        )
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.return_value = response

            workbook, _ = request_transform(
                pd.DataFrame({"name": ["Ada"]}),
                "Maak een werkblad",
                "test-key",
                "https://api.example.com/v1",
                "test-model",
            )

        request = openai.return_value.chat.completions.create.call_args.kwargs
        self.assertTrue(request["stream"])
        self.assertNotIn("max_tokens", request)
        self.assertIn("Hulpfuncties met parameters en return", request["messages"][0]["content"])
        self.assertIn("isinstance, any, all", request["messages"][0]["content"])
        self.assertEqual(workbook.sheetnames, ["Data"])

    def test_truncated_stream_reports_clear_error(self):
        with patch("main.OpenAI") as openai:
            openai.return_value.chat.completions.create.return_value = stream_chunks(
                "ws = wb.create_sheet(", finish_reason="length"
            )

            with self.assertRaisesRegex(ValueError, "afgekapt.*maximale outputlengte"):
                request_transform(
                    pd.DataFrame({"name": ["Ada"]}),
                    "Maak een werkblad",
                    "",
                    "http://localhost:11434/v1",
                    "llama3.2",
                    provider="Ollama (lokaal)",
                )

    def test_build_workbook_adds_tables_formulas_styles_and_validation(self):
        frame = pd.DataFrame(
            {
                "Bedrijfsnaam": ["Acme", "Example"],
                "Status": ["Actief", "Inactief"],
            }
        )
        code = """
headers = [str(column) for column in df.columns]
column_indexes = {column: index for index, column in enumerate(df.columns)}
ws = wb.create_sheet("Bedrijven")
ws.append(headers)
for row in df.itertuples(index=False, name=None):
    if row[0]:
        ws.append(list(row))
    else:
        ws.append(["(leeg)", ""])
ws["C2"] = "=COUNTA(A2:A3)"
ws["A1"].font = Font(bold=True, color="FFFFFF")
ws["A1"].fill = PatternFill(fill_type="solid", fgColor="1F4E78")
table = Table(displayName="BedrijvenTabel", ref="A1:B3")
table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws.add_table(table)
validation = DataValidation(type="list", formula1='"Actief,Inactief"', allow_blank=True)
ws.add_data_validation(validation)
validation.add("B2:B3")
ws.conditional_formatting.add(
    "B2:B3",
    CellIsRule(
        operator="equal",
        formula=['"Actief"'],
        fill=PatternFill(fill_type="solid", fgColor="C6EFCE"),
    ),
)
ws.conditional_formatting.add(
    "A2:A3",
    FormulaRule(
        formula=['A2="Acme"'],
        font=Font(bold=True),
    ),
)
ws.freeze_panes = "A2"
"""

        workbook = build_workbook(frame, code)
        sheet = workbook["Bedrijven"]

        self.assertEqual(workbook.sheetnames, ["Bedrijven"])
        self.assertEqual(sheet["A2"].value, "Acme")
        self.assertEqual(sheet["C2"].value, "=COUNTA(A2:A3)")
        self.assertTrue(sheet["A1"].font.bold)
        self.assertEqual(sheet["A1"].fill.fgColor.rgb, "001F4E78")
        self.assertIn("BedrijvenTabel", sheet.tables)
        self.assertEqual(len(sheet.data_validations.dataValidation), 1)
        self.assertTrue(sheet.conditional_formatting)
        self.assertEqual(sheet.freeze_panes, "A2")
        self.assertIn("Tabbladen: Bedrijven", preview_workbook(workbook))
        self.assertIn("Acme", preview_workbook(workbook))
        with tempfile.TemporaryDirectory() as temp_dir:
            destination = Path(temp_dir) / "resultaat.xlsx"
            workbook.save(destination)
            saved_workbook = load_workbook(destination)

        self.assertEqual(saved_workbook.sheetnames, ["Bedrijven"])
        self.assertIn("BedrijvenTabel", saved_workbook["Bedrijven"].tables)
        self.assertEqual(saved_workbook["Bedrijven"]["C2"].value, "=COUNTA(A2:A3)")
        self.assertEqual(len(saved_workbook["Bedrijven"].data_validations.dataValidation), 1)

    def test_rejects_imports_and_system_access(self):
        for code in (
            "import os",
            "open('secret.xlsx')",
            "os.system('whoami')",
            "eval('1 + 1')",
            "exec('pass')",
            "wb.save('output.xlsx')",
            "df = df.__class__",
            "wb.__class__",
            "sys.exit()",
            "subprocess.run([])",
            "try:\n    pass\nexcept Exception:\n    pass",
            "global value",
            "with wb.create_sheet('Data') as sheet:\n    pass",
        ):
            with self.subTest(code=code):
                with self.assertRaises(ValueError):
                    validate_transform_code(code)

    def test_workbook_code_allows_loops_conditionals_and_comprehensions(self):
        code = """
ws = wb.create_sheet("Data")
headers = [str(column) for column in df.columns]
column_indexes = {column: index for index, column in enumerate(df.columns)}
ws.append(headers)
for _, row in df.iterrows():
    if row[0] is not None:
        ws.append(list(row))
    else:
        ws.append(["(leeg)"])
_temp = [_temp for _temp in df.columns]
"""
        self.assertEqual(validate_transform_code(code), code)

    def test_workbook_code_supports_helpers_f_strings_and_safe_builtins(self):
        frame = pd.DataFrame({"name": ["Ada", None], "score": [3.141, 2.718]})
        code = """
def write_rows(sheet, source):
    row_count = 0
    for _, row in source.iterrows():
        if isinstance(row.iloc[0], str):
            sheet.append([f"{row.iloc[0]}: {round(float(row.iloc[1]), 1)}"])
            row_count += 1
        else:
            sheet.append(["(leeg)"])
    return row_count

ws = wb.create_sheet("Data")
row_count = write_rows(ws, df)
column_positions = {str(column): index for index, column in enumerate(df.columns)}
column_names = {str(column) for column in df.columns}
column_iterator = (column for column in df.columns)
column_count = sum(1 for _column in column_iterator)
labels = list(column_names)
has_name = any(isinstance(label, str) for label in labels)
all_names_are_strings = all(isinstance(label, str) for label in labels)
mapping = dict(zip(labels, range(len(labels))))
valid_count = len(mapping) if has_name and all_names_are_strings else 0
ws["B1"] = f"{row_count}/{max(1, len(df))}:{valid_count}:{column_count}"
"""

        self.assertEqual(validate_transform_code(code), code)
        workbook = build_workbook(frame, code)

        self.assertEqual(workbook["Data"]["A1"].value, "Ada: 3.1")
        self.assertEqual(workbook["Data"]["A2"].value, "(leeg)")
        self.assertEqual(workbook["Data"]["B1"].value, "1/2:2:2")

    def test_workbook_code_supports_assigned_and_inline_lambdas(self):
        code = """
ws = wb.create_sheet("Data")
as_text = lambda value: str(value)
ws.append([as_text(value) for value in df.columns])
ws.append([(lambda value: str(value))(value) for value in df.iloc[0]])
"""
        frame = pd.DataFrame({"number": [7]})

        workbook = build_workbook(frame, code)

        self.assertEqual(workbook["Data"]["A1"].value, "number")
        self.assertEqual(workbook["Data"]["A2"].value, "7")

    def test_underscore_names_are_allowed_but_dunder_names_are_rejected(self):
        code = """
ws = wb.create_sheet("Data")
for _, row in df.iterrows():
    ws.append(list(row))
_temp = [column for column in df.columns]
"""
        self.assertEqual(validate_transform_code(code), code)
        private_helper_code = """
def _helper(_rij):
    return _rij
ws = wb.active
_ = 1
ws._add_table(_helper(_))
"""
        self.assertEqual(validate_transform_code(private_helper_code), private_helper_code)
        for code in (
            "__private = 1",
            "ws.__class__",
            "def __helper():\n    pass",
            "def helper(__argument):\n    pass",
            "values = [column for __column in df.columns]",
        ):
            with self.subTest(code=code):
                with self.assertRaises(ValueError):
                    validate_transform_code(code)

    def test_main_guard_is_unwrapped_and_unlisted_methods_are_allowed(self):
        frame = pd.DataFrame({"value": [1]})
        code = """
if __name__ == "__main__":
    import pandas as pd
    ws = wb.create_sheet("Data")
    ws.append(list(df.columns))
    ws.append(list(df.iloc[0]))
"""

        workbook = build_workbook(frame, code)

        self.assertEqual(workbook["Data"]["A1"].value, "value")
        self.assertEqual(workbook["Data"]["A2"].value, 1)
        self.assertEqual(validate_transform_code("value = df.mean()"), "value = df.mean()")

    def test_workbook_code_allows_safe_collection_methods_and_blocks_io(self):
        code = """
items = [1, 2]
position = items.index(2)
items.extend([3])
mapping = {"a": 1}
keys = list(mapping.keys())
values = list(mapping.values())
entries = list(mapping.items())
value = mapping.get("a")
removed = mapping.pop("a")
mapping.update({"b": 2})
values.append(position)
unique_values = set()
unique_values.add(value)
"""
        self.assertEqual(validate_transform_code(code), code)

        for code, blocked_name in (
            ('pd.read_excel("input.xlsx")', "read_excel"),
            ('df.to_excel("output.xlsx")', "to_excel"),
            ("wb.remove(wb.active)", "remove"),
            ("wb.save('output.xlsx')", "save"),
        ):
            with self.subTest(code=code):
                with self.assertRaisesRegex(
                    ValueError, f"Niet-toegestane functie of methode: {blocked_name}\\."
                ):
                    validate_transform_code(code)

        with self.assertRaisesRegex(ValueError, "__class__"):
            validate_transform_code("value = df.__class__")

    def test_workbook_code_can_transform_df_before_building_sheets(self):
        frame = pd.DataFrame({"value": [1, None, 2]})
        code = """
df = df.dropna()
ws = wb.create_sheet("Data")
ws.append(list(df.columns))
for row in df.itertuples(index=False, name=None):
    ws.append(list(row))
"""

        workbook = build_workbook(frame, code)

        self.assertEqual(workbook["Data"]["A2"].value, 1)
        self.assertEqual(workbook["Data"]["A3"].value, 2)

    def test_build_workbook_requires_at_least_one_sheet(self):
        with self.assertRaises(ValueError):
            build_workbook(pd.DataFrame({"value": [1]}), "df = df.dropna()")

    def test_build_workbook_uses_workbook_reassigned_in_exec_namespace(self):
        code = """
wb = Workbook()
ws = wb.active
ws.title = "Replacement"
ws.append(["generated"])
"""

        workbook = build_workbook(pd.DataFrame({"value": [1]}), code)

        self.assertEqual(workbook.sheetnames, ["Replacement"])
        self.assertEqual(workbook["Replacement"]["A1"].value, "generated")

    def test_build_workbook_calls_uninvoked_top_level_entrypoint(self):
        code = """
def maak_werkboek(df, wb):
    ws = wb.create_sheet("Generated")
    ws.append(list(df.columns))
    for row in df.itertuples(index=False, name=None):
        ws.append(list(row))
"""

        workbook = build_workbook(pd.DataFrame({"name": ["Ada"]}), code)

        self.assertEqual(workbook.sheetnames, ["Generated"])
        self.assertEqual(workbook["Generated"]["A2"].value, "Ada")


if __name__ == "__main__":
    unittest.main()
