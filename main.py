import ast
import ipaddress
import json
import os
import re
import sys
import traceback
from pathlib import Path
from urllib.parse import urlsplit

import numpy as np
import pandas as pd
from dotenv import load_dotenv
from openai import OpenAI
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
load_dotenv(APP_DIR / ".env")

PROVIDERS = {
    "OpenAI": {
        "key": "OPENAI_API_KEY",
        "url": "OPENAI_BASE_URL",
        "model": "OPENAI_MODEL",
        "default_url": "https://generativelanguage.googleapis.com/v1beta/openai/",
        "default_model": "gpt-4o-mini",
    },
    "Azure OpenAI (EU)": {
        "key": "AZURE_OPENAI_API_KEY",
        "url": "AZURE_OPENAI_BASE_URL",
        "model": "AZURE_OPENAI_MODEL",
        "default_url": "",
        "default_model": "",
    },
    "Mistral EU": {
        "key": "MISTRAL_API_KEY",
        "url": "MISTRAL_BASE_URL",
        "model": "MISTRAL_MODEL",
        "default_url": "https://api.mistral.ai/v1",
        "default_model": "codestral-latest",
    },
    "Ollama (lokaal)": {
        "key": "OLLAMA_API_KEY",
        "url": "OLLAMA_BASE_URL",
        "model": "OLLAMA_MODEL",
        "default_url": "http://localhost:11434/v1",
        "default_model": "qwen2.5-coder:7b",
    },
}

SAFE_FACTORY_NAMES = {
    "Alignment",
    "Border",
    "CellIsRule",
    "Comment",
    "DataValidation",
    "DefinedName",
    "Font",
    "FormulaRule",
    "NamedStyle",
    "PatternFill",
    "Side",
    "Table",
    "TableStyleInfo",
    "Workbook",
    "date",
    "datetime",
    "dataframe_to_rows",
    "column_index_from_string",
    "get_column_letter",
    "safe_int",
    "to_num",
}
SAFE_BUILTIN_NAMES = {
    "abs",
    "all",
    "any",
    "bool",
    "dict",
    "enumerate",
    "float",
    "int",
    "isinstance",
    "len",
    "list",
    "max",
    "min",
    "range",
    "reversed",
    "round",
    "set",
    "sorted",
    "str",
    "sum",
    "tuple",
    "zip",
    "print",
}
SAFE_EXCEPTION_NAMES = {
    "AttributeError",
    "Exception",
    "IndexError",
    "KeyError",
    "TypeError",
    "ValueError",
    "ZeroDivisionError",
}
SAFE_BUILTIN_NAMES |= SAFE_EXCEPTION_NAMES
SAFE_MODULE_NAMES = {"datetime", "math", "re"}
SAFE_IMPORT_ROOTS = {
    "_strptime",
    "calendar",
    "collections",
    "copy",
    "csv",
    "datetime",
    "decimal",
    "fractions",
    "functools",
    "io",
    "itertools",
    "json",
    "math",
    "numpy",
    "openpyxl",
    "operator",
    "pandas",
    "random",
    "re",
    "statistics",
    "string",
    "time",
    "typing",
    "unicodedata",
}
SAFE_OPENPYXL_IMPORTS = {
    "openpyxl.comments",
    "openpyxl.formatting.rule",
    "openpyxl.styles",
    "openpyxl.utils",
    "openpyxl.utils.cell",
    "openpyxl.utils.dataframe",
    "openpyxl.worksheet.datavalidation",
    "openpyxl.worksheet.table",
    "openpyxl.workbook.defined_name",
}
SAFE_IMPORTED_CALL_NAMES = {
    "Alignment",
    "Border",
    "CellIsRule",
    "Comment",
    "DataValidation",
    "DefinedName",
    "Font",
    "FormulaRule",
    "NamedStyle",
    "PatternFill",
    "Side",
    "Table",
    "TableStyleInfo",
    "Workbook",
    "abs",
    "all",
    "any",
    "array",
    "arange",
    "ceil",
    "column_index_from_string",
    "concat",
    "date",
    "datetime",
    "defaultdict",
    "deque",
    "dumps",
    "get_column_letter",
    "isfinite",
    "isnan",
    "isna",
    "loads",
    "mean",
    "median",
    "nan",
    "notna",
    "ones",
    "partial",
    "range_boundaries",
    "reduce",
    "round",
    "sqrt",
    "stdev",
    "to_datetime",
    "to_numeric",
    "to_timedelta",
    "timedelta",
    "timezone",
    "where",
    "zeros",
}
BLOCKED_ATTRIBUTE_NAMES = {
    "builtins",
    "os",
    "pathlib",
    "shutil",
    "socket",
    "subprocess",
    "sys",
}
RESERVED_NAMES = (
    {"df", "np", "pd", "wb"}
    | SAFE_FACTORY_NAMES
    | SAFE_BUILTIN_NAMES
    | SAFE_MODULE_NAMES
    | SAFE_IMPORT_ROOTS
)
BLOCKED_NAMES = {
    "compile",
    "delattr",
    "eval",
    "exec",
    "getattr",
    "globals",
    "locals",
    "open",
    "os",
    "setattr",
    "subprocess",
    "sys",
    "__import__",
}
BLOCKED_METHOD_NAMES = {
    "open",
    "load_workbook",
    "save_workbook",
    "ExcelWriter",
    "ExcelFile",
    "ExcelReader",
    "HDFStore",
    "read_csv",
    "read_excel",
    "read_parquet",
    "read_sql",
    "read_json",
    "read_pickle",
    "read_html",
    "read_table",
    "to_csv",
    "to_excel",
    "to_parquet",
    "to_sql",
    "to_json",
    "to_pickle",
    "to_html",
    "save",
    "load",
    "system",
    "popen",
    "exec",
    "eval",
    "compile",
    "rmdir",
    "unlink",
    "remove",
    "dump",
    "savetxt",
    "savez",
    "savez_compressed",
    "loadtxt",
    "genfromtxt",
    "open_memmap",
    "get_handle",
    "FileIO",
    "open_code",
    "read_fwf",
    "read_sas",
    "read_stata",
    "read_feather",
    "read_orc",
    "read_spss",
    "read_xml",
    "read_clipboard",
    "memmap",
}
ALLOWED_AST_NODES = (
    ast.Module,
    ast.Import,
    ast.ImportFrom,
    ast.alias,
    ast.Assign,
    ast.AugAssign,
    ast.Assert,
    ast.Delete,
    ast.Expr,
    ast.FunctionDef,
    ast.Try,
    ast.ExceptHandler,
    ast.arguments,
    ast.arg,
    ast.Return,
    ast.Lambda,
    ast.For,
    ast.If,
    ast.Raise,
    ast.While,
    ast.Break,
    ast.Continue,
    ast.Pass,
    ast.Name,
    ast.Load,
    ast.Store,
    ast.Del,
    ast.Constant,
    ast.Subscript,
    ast.List,
    ast.Tuple,
    ast.Dict,
    ast.ListComp,
    ast.DictComp,
    ast.SetComp,
    ast.GeneratorExp,
    ast.comprehension,
    ast.Set,
    ast.JoinedStr,
    ast.FormattedValue,
    ast.Slice,
    ast.Attribute,
    ast.Call,
    ast.Starred,
    ast.keyword,
    ast.BinOp,
    ast.UnaryOp,
    ast.BoolOp,
    ast.Compare,
    ast.IfExp,
    ast.And,
    ast.Or,
    ast.Not,
    ast.Add,
    ast.Sub,
    ast.Mult,
    ast.MatMult,
    ast.Pow,
    ast.Div,
    ast.FloorDiv,
    ast.Mod,
    ast.BitOr,
    ast.BitAnd,
    ast.BitXor,
    ast.Invert,
    ast.UAdd,
    ast.USub,
    ast.LShift,
    ast.RShift,
    ast.Eq,
    ast.NotEq,
    ast.Lt,
    ast.LtE,
    ast.Gt,
    ast.GtE,
    ast.In,
    ast.NotIn,
    ast.Is,
    ast.IsNot,
    ast.Yield,
    ast.YieldFrom,
)


BLOCKED_AST_NODES = (
    ast.Global,
    ast.Nonlocal,
    ast.AsyncFunctionDef,
    ast.Await,
)


MAX_GENERATED_LOOP_ITERATIONS = 100_000
MAX_GENERATED_OUTPUT_TOKENS = 16_000
MAX_EXTRACTION_ATTEMPTS = 3
MAX_API_SAMPLE_CHARACTERS = 20_000

WORKSHEET_ORDER = (
    "Uitleg",
    "Zoeken",
    "Voeg een nieuw bedrijf toe",
    "Registreer contactmoment",
    "Bedrijven",
    "Contactpersonen",
    "Contactmomenten",
    "Gewassen",
    "Activiteiten",
    "Snel overzicht",
    "Cijfers",
    "Foutcontrole",
    "Archief",
    "Lijsten",
)

TABLE_SCHEMAS = {
    "Bedrijven": {
        "name": "tblBedrijven",
        "style": "TableStyleMedium2",
        "columns": [
            "Klantnummer",
            "Bedrijfsnaam",
            "Rechtsvorm",
            "Type",
            "Hoofdgewas",
            "Status",
            "Telefoon",
            "E-mail algemeen",
            "Adres",
            "Postcode",
            "Plaats",
            "Land",
            "KvK-nummer",
            "LTO-organisatie",
            "LTO-afdeling",
            "LTO-nummer",
            "Intern contact",
            "Verzendwijze",
            "Bron",
            "Laatst gewijzigd",
            "Gewijzigd door",
            "Aantal contactpersonen (auto)",
            "Laatste contact (auto)",
            "Opmerkingen",
        ],
        "input_columns": [
            "Klantnummer",
            "Bedrijfsnaam",
            "Rechtsvorm",
            "Type",
            "Hoofdgewas",
            "Status",
            "Telefoon",
            "E-mail algemeen",
            "Adres",
            "Postcode",
            "Plaats",
            "Land",
            "KvK-nummer",
            "LTO-organisatie",
            "LTO-afdeling",
            "LTO-nummer",
            "Intern contact",
            "Verzendwijze",
            "Bron",
            "Laatst gewijzigd",
            "Gewijzigd door",
            "Opmerkingen",
        ],
    },
    "Contactpersonen": {
        "name": "tblContactpersonen",
        "style": "TableStyleMedium9",
        "columns": [
            "Klantnummer",
            "Bedrijfsnaam (auto)",
            "Hoofdcontact",
            "Aanhef",
            "Voornaam",
            "Tussenvoegsel",
            "Achternaam",
            "Functie",
            "Mobiel",
            "Telefoon direct",
            "E-mail",
            "Nieuwsbrief (toestemming)",
            "Status",
            "Opmerkingen",
            "Open bedrijf",
        ],
        "input_columns": [
            "Klantnummer",
            "Hoofdcontact",
            "Aanhef",
            "Voornaam",
            "Tussenvoegsel",
            "Achternaam",
            "Functie",
            "Mobiel",
            "Telefoon direct",
            "E-mail",
            "Nieuwsbrief (toestemming)",
            "Status",
            "Opmerkingen",
        ],
    },
    "Contactmomenten": {
        "name": "tblContact",
        "style": "TableStyleMedium3",
        "columns": [
            "Datum",
            "Klantnummer",
            "Bedrijfsnaam (auto)",
            "Contactpersoon",
            "Soort",
            "Medewerker",
            "Onderwerp / samenvatting",
            "Vervolgactie",
            "Actie vóór",
            "Afgerond",
            "Open bedrijf",
        ],
        "input_columns": [
            "Datum",
            "Klantnummer",
            "Contactpersoon",
            "Soort",
            "Medewerker",
            "Onderwerp / samenvatting",
            "Vervolgactie",
            "Actie vóór",
            "Afgerond",
        ],
    },
    "Gewassen": {
        "name": "tblGewassen",
        "style": "TableStyleMedium4",
        "columns": [
            "Klantnummer",
            "Bedrijfsnaam (auto)",
            "Gewas",
            "Areaal (ha)",
            "Teelt",
            "Opmerking",
        ],
        "input_columns": [
            "Klantnummer",
            "Gewas",
            "Areaal (ha)",
            "Teelt",
            "Opmerking",
        ],
    },
    "Activiteiten": {
        "name": "tblActiviteiten",
        "style": "TableStyleMedium7",
        "columns": [
            "Klantnummer",
            "Bedrijfsnaam (auto)",
            "Soort",
            "Activiteit",
            "Startdatum",
            "Einddatum / opgezegd per",
            "Rol",
            "Opmerking",
            "Open bedrijf",
        ],
        "input_columns": [
            "Klantnummer",
            "Soort",
            "Activiteit",
            "Startdatum",
            "Einddatum / opgezegd per",
            "Rol",
            "Opmerking",
        ],
    },
    "Archief": {
        "name": "tblArchief",
        "style": "TableStyleLight1",
        "columns": [
            "Klantnummer",
            "Bedrijfsnaam",
            "Soort",
            "Activiteit",
            "Jaar",
            "Rol",
            "Opmerking",
        ],
        "input_columns": [
            "Klantnummer",
            "Bedrijfsnaam",
            "Soort",
            "Activiteit",
            "Jaar",
            "Rol",
            "Opmerking",
        ],
    },
}

LIST_DEFINITIONS = {
    "lijst_Type": (
        "Type",
        (
            "Teler",
            "Plantenkweker",
            "Afzet",
            "Toeleverancier",
            "Mechanisatie",
            "Advies",
            "Accountant",
            "Bank",
            "Verzekering",
            "Onderwijs",
            "Uitzendbureau",
            "Overig",
        ),
    ),
    "lijst_Gewas": (
        "Gewas",
        (
            "Aardbei",
            "Asperge",
            "Bloemkool",
            "Broccoli",
            "IJsbergsla",
            "Kool",
            "Sluitkool",
            "Spruiten",
            "Peen",
            "Prei",
            "Ui",
            "Witlof",
            "Pootaardappel",
            "Pioen",
            "Kleine gewassen",
            "Divers",
        ),
    ),
    "lijst_Status": (
        "Status",
        ("Actief", "Potentieel", "Gestopt", "Opgeheven", "Adres onjuist"),
    ),
    "lijst_Persoonstatus": ("Persoonstatus", ("Actief", "Vertrokken")),
    "lijst_Rechtsvorm": (
        "Rechtsvorm",
        ("B.V.", "Maatschap", "VOF", "Eenmanszaak", "Stichting", "Coöperatie", "Overig"),
    ),
    "lijst_Aanhef": ("Aanhef", ("Dhr.", "Mevr.", "Fam.", "T.a.v. directie")),
    "lijst_Land": ("Land", ("Nederland", "België", "Duitsland", "Overig")),
    "lijst_Intern": ("Intern contact", ("JB", "MB", "NB", "RH", "Nieuw")),
    "lijst_LTO": ("LTO-organisatie", ("LTO Noord", "ZLTO", "LLTB", "Geen")),
    "lijst_Verzendwijze": ("Verzendwijze", ("Digitaal", "Post", "Beide")),
    "lijst_JaNee": ("Ja/Nee", ("Ja", "Nee")),
    "lijst_Contactsoort": (
        "Contactsoort",
        ("Klant belde ons", "Wij belden klant", "E-mail", "Bezoek", "Overig"),
    ),
    "lijst_Soort": (
        "Soort",
        (
            "Evenement",
            "Vakblad/abonnement",
            "Lidmaatschap/pakket",
            "Cursus",
            "Advertentie",
            "Werkgroep",
            "Mailing",
            "Overig",
        ),
    ),
    "lijst_Rol": (
        "Rol",
        (
            "Deelnemer",
            "Standhouder",
            "Adverteerder",
            "Sponsor",
            "Abonnee",
            "Lid",
            "Uitgenodigd",
            "Potentieel",
        ),
    ),
    "lijst_Teelt": (
        "Teelt",
        ("Vollegrond", "Glas", "Stellingen", "Opkweek", "Biologisch"),
    ),
}


def _is_safe_import_name(name):
    if not isinstance(name, str) or any(
        part.startswith("__") for part in name.split(".")
    ):
        return False
    module_root = name.split(".", 1)[0]
    if module_root not in SAFE_IMPORT_ROOTS:
        return False
    if module_root == "openpyxl":
        return name == "openpyxl" or name in SAFE_OPENPYXL_IMPORTS
    if module_root in {"numpy", "pandas"}:
        return name == module_root
    return True


def _bounded_range(*args):
    values = range(*args)
    if len(values) > MAX_GENERATED_LOOP_ITERATIONS:
        raise ValueError(
            f"Een gegenereerde lus mag maximaal {MAX_GENERATED_LOOP_ITERATIONS:,} iteraties bevatten."
        )
    return values


class _BoundWhileLoops(ast.NodeTransformer):
    def __init__(self, existing_names):
        self.existing_names = existing_names
        self.counter = 0

    def visit_While(self, node):
        self.generic_visit(node)
        name = f"ai_while_iterations_{self.counter}"
        while name in self.existing_names:
            self.counter += 1
            name = f"ai_while_iterations_{self.counter}"
        self.existing_names.add(name)
        self.counter += 1

        counter_load = ast.Name(id=name, ctx=ast.Load())
        increment = ast.AugAssign(
            target=ast.Name(id=name, ctx=ast.Store()),
            op=ast.Add(),
            value=ast.Constant(value=1),
        )
        limit_check = ast.If(
            test=ast.Compare(
                left=counter_load,
                ops=[ast.Gt()],
                comparators=[ast.Constant(value=MAX_GENERATED_LOOP_ITERATIONS)],
            ),
            body=[
                ast.Raise(
                    exc=ast.Call(
                        func=ast.Name(id="ValueError", ctx=ast.Load()),
                        args=[
                            ast.Constant(
                                value=(
                                    "Een gegenereerde lus mag maximaal "
                                    f"{MAX_GENERATED_LOOP_ITERATIONS:,} iteraties bevatten."
                                )
                            )
                        ],
                        keywords=[],
                    ),
                    cause=None,
                )
            ],
            orelse=[],
        )
        node.body = [increment, limit_check, *node.body]
        initializer = ast.Assign(
            targets=[ast.Name(id=name, ctx=ast.Store())],
            value=ast.Constant(value=0),
        )
        return [initializer, node]


def parse_context_rows(value):
    try:
        rows = int(value)
    except (TypeError, ValueError) as exc:
        raise ValueError("Het aantal voorbeeldrijen moet een geheel getal zijn van 0 tot en met 1000.") from exc
    if not 0 <= rows <= 1000:
        raise ValueError("Het aantal voorbeeldrijen moet tussen 0 en 1000 liggen.")
    return rows


def build_api_sample(frame, context_rows=3):
    """Serialize leading rows and non-empty examples from sparse columns."""
    context_rows = parse_context_rows(context_rows)
    columns = [str(column) for column in frame.columns]
    leading_values = list(
        frame.head(context_rows).itertuples(index=False, name=None)
    )
    compact_rows = [
        {
            column: value
            for column, value in zip(columns, row)
            if pd.notna(value)
        }
        for row in leading_values
    ]
    sparse_column_examples = {}
    for column_index, column in enumerate(columns):
        if any(
            pd.notna(row[column_index])
            and not (
                isinstance(row[column_index], str)
                and not row[column_index].strip()
            )
            for row in leading_values
        ):
            continue

        values = [
            str(value)
            for value in frame.iloc[:, column_index]
            if pd.notna(value)
            and not (isinstance(value, str) and not value.strip())
        ]
        if values:
            example_indexes = sorted({0, len(values) // 2, len(values) - 1})
            sparse_column_examples[column] = [
                values[index] for index in example_indexes
            ]

    def serialize_sample(value_limit):
        trimmed_examples = {
            column: [
                value
                if len(value) <= value_limit
                else value[: max(0, value_limit - 1)] + "…"
                for value in values
            ]
            for column, values in sparse_column_examples.items()
        }
        payload = json.dumps(
            {
                "columns": columns,
                "first_rows_non_empty": compact_rows,
                "sparse_column_examples": trimmed_examples,
            },
            ensure_ascii=False,
            default=str,
            separators=(",", ":"),
        )
        return payload

    payload = serialize_sample(256)
    if len(payload) <= MAX_API_SAMPLE_CHARACTERS:
        return payload

    lower_limit = 1
    upper_limit = 256
    payload = serialize_sample(lower_limit)
    while lower_limit < upper_limit:
        value_limit = (lower_limit + upper_limit + 1) // 2
        candidate = serialize_sample(value_limit)
        if len(candidate) <= MAX_API_SAMPLE_CHARACTERS:
            lower_limit = value_limit
            payload = candidate
        else:
            upper_limit = value_limit - 1
    return payload


def validate_api_base_url(base_url, provider):
    parsed_url = urlsplit(base_url.strip())
    if (
        not parsed_url.hostname
        or parsed_url.username
        or parsed_url.password
        or parsed_url.query
        or parsed_url.fragment
    ):
        raise ValueError("Vul een geldige API-basis-URL in, zonder inloggegevens.")
    if parsed_url.scheme.lower() == "https":
        return
    if parsed_url.scheme.lower() == "http" and provider == "Ollama (lokaal)":
        hostname = parsed_url.hostname.lower()
        try:
            is_loopback = ipaddress.ip_address(hostname).is_loopback
        except ValueError:
            is_loopback = hostname == "localhost"
        if is_loopback:
            return
    raise ValueError(
        "Gebruik HTTPS voor API-providers. Ollama mag HTTP gebruiken als de server op "
        "deze computer draait (localhost of 127.0.0.1)."
    )


def validate_public_api_base_url(base_url):
    """Strikte SSRF-bescherming voor door gebruikers opgegeven API-basis-URL's.

    Alleen https:// is toegestaan. Lokale, interne en link-local bestemmingen
    (localhost, 127.0.0.0/8, 10.x, 172.16.x, 192.168.x, 169.254.x, ::1, ...)
    worden geblokkeerd, zodat de server geen verzoeken naar zichzelf of het
    interne netwerk kan sturen.
    """
    parsed_url = urlsplit(base_url.strip())
    if parsed_url.scheme.lower() != "https":
        raise ValueError("Gebruik een https://-URL als API-basis-URL.")
    hostname = (parsed_url.hostname or "").lower()
    if not hostname or parsed_url.username or parsed_url.password:
        raise ValueError("Vul een geldige API-basis-URL in, zonder inloggegevens.")
    if hostname == "localhost" or hostname.endswith(".localhost"):
        raise ValueError("Lokale hostnamen zijn niet toegestaan als API-basis-URL.")
    ip = None
    try:
        ip = ipaddress.ip_address(hostname)
    except ValueError:
        if hostname.isdigit():
            try:
                ip = ipaddress.ip_address(int(hostname))
            except ValueError:
                ip = None
    if ip is not None and (
        ip.is_loopback
        or ip.is_private
        or ip.is_link_local
        or ip.is_unspecified
        or ip.is_reserved
        or ip.is_multicast
    ):
        raise ValueError(
            "Interne of lokale IP-adressen zijn niet toegestaan als API-basis-URL."
        )


def extract_python_code(response_text):
    text = response_text.strip()
    fenced = re.search(
        r"```(?:python)?\s*(.*?)\s*```",
        text,
        flags=re.IGNORECASE | re.DOTALL,
    )
    code = fenced.group(1).strip() if fenced else text
    if not code:
        raise ValueError("Het model gaf geen code terug.")
    return code


def extract_vba_code(response_text):
    text = response_text.strip()
    fenced = re.search(
        r"```(?:vba|vb|visual basic)?\s*(.*?)\s*```",
        text,
        flags=re.IGNORECASE | re.DOTALL,
    )
    code = fenced.group(1).strip() if fenced else text
    if not code:
        raise ValueError("Het model gaf geen VBA-code terug.")
    return code


def validate_vba_module(code):
    required_procedures = {
        "voegnieuwbedrijftoe",
        "registreercontactmoment",
    }
    procedure_names = re.findall(
        r"(?im)^\s*(?:(?:Public|Private|Friend)\s+)?"
        r"(?:Sub|Function)\s+([A-Za-z_]\w*)\s*\(",
        code,
    )
    procedure_parameters = re.findall(
        r"(?im)^\s*(?:(?:Public|Private|Friend)\s+)?"
        r"(?:Sub|Function)\s+[A-Za-z_]\w*\s*\(([^)]*)\)",
        code,
    )
    if (
        len(procedure_names) != len(required_procedures)
        or {name.casefold() for name in procedure_names} != required_procedures
    ):
        raise ValueError(
            "De VBA-uitvoer moet precies VoegNieuwBedrijfToe en "
            "RegistreerContactmoment bevatten."
        )
    if len(procedure_parameters) != len(required_procedures) or any(
        parameters.strip() for parameters in procedure_parameters
    ):
        raise ValueError("De macro's mogen geen invoerargumenten hebben.")
    if not re.search(r"(?im)^\s*Option\s+Explicit\s*$", code):
        raise ValueError("De VBA-uitvoer moet Option Explicit bevatten.")
    if len(re.findall(r"(?im)^\s*End\s+Sub\s*$", code)) != len(required_procedures):
        raise ValueError("De VBA-uitvoer bevat onvolledige macro's.")
    if not code.isascii() or len(code) > 30000:
        raise ValueError("De VBA-uitvoer moet ASCII-code zijn van maximaal 30.000 tekens.")
    if re.search(r"(?im)^\s*Attribute\s+VB_Name\b", code):
        raise ValueError("De AI mag geen eigen VB_Name-attribuut toevoegen.")

    forbidden_constructs = re.compile(
        r"\b(?:Shell|CreateObject|GetObject|Declare|Open|Kill|MkDir|RmDir|"
        r"FileSystemObject|WinHttp|XMLHTTP|URLDownloadToFile|WScript|"
        r"CallByName|ExecuteExcel4Macro|MacScript|SendKeys|Environ)\b|"
        r"\bApplication\s*\.\s*Run\b|"
        r"\bOn\s+Error\s+Resume\s+Next\b|"
        r"\b(?:Workbook_Open|Auto_Open)\b",
        re.IGNORECASE,
    )
    if forbidden_constructs.search(code):
        raise ValueError(
            "De VBA-uitvoer bevat een niet-toegestane macro-, bestand- of "
            "systeemconstructie."
        )
    return code


class GeneratedCodeSyntaxError(ValueError):
    pass


class GeneratedCodeTruncatedError(ValueError):
    pass


def strip_safe_imports(code):
    if len(code) > 100_000:
        return code
    try:
        tree = ast.parse(code, mode="exec")
    except SyntaxError:
        return code

    has_main_guard = False
    unwrapped_body = []
    for node in tree.body:
        if (
            isinstance(node, ast.If)
            and isinstance(node.test, ast.Compare)
            and isinstance(node.test.left, ast.Name)
            and node.test.left.id == "__name__"
            and len(node.test.ops) == 1
            and isinstance(node.test.ops[0], ast.Eq)
            and len(node.test.comparators) == 1
            and isinstance(node.test.comparators[0], ast.Constant)
            and node.test.comparators[0].value == "__main__"
        ):
            has_main_guard = True
            unwrapped_body.extend(node.body)
        else:
            unwrapped_body.append(node)
    if has_main_guard:
        tree.body = unwrapped_body
        return ast.unparse(tree)
    return code


def validate_transform_code(code):
    if len(code) > 100_000:
        raise ValueError("De gegenereerde code is te lang.")
    try:
        tree = ast.parse(code, mode="exec")
    except SyntaxError as exc:
        location = f" op regel {exc.lineno}" if exc.lineno is not None else ""
        if exc.offset is not None:
            location += f", kolom {exc.offset}"
        raise GeneratedCodeSyntaxError(
            f"De AI-code bevat een syntaxfout{location}: {exc.msg}."
        ) from exc
    nodes = list(ast.walk(tree))
    if len(tree.body) > 500 or len(nodes) > 20_000:
        raise ValueError("De gegenereerde code bevat te veel instructies.")

    assigned_names = set(SAFE_EXCEPTION_NAMES)
    function_names = set()
    imported_callable_names = set()

    def collect_target_names(target):
        for target_node in ast.walk(target):
            if isinstance(target_node, ast.Name):
                assigned_names.add(target_node.id)

    for node in nodes:
        if isinstance(node, ast.Name):
            if node.id.startswith("__"):
                raise ValueError("Privé- en speciale namen zijn niet toegestaan.")
            if node.id in BLOCKED_NAMES:
                raise ValueError(f"Niet-toegestane naam in code: {node.id}.")
            if isinstance(node.ctx, (ast.Store, ast.Del)):
                if node.id in RESERVED_NAMES and node.id not in {"df", "wb"}:
                    raise ValueError(f"De code mag de naam {node.id} niet overschrijven.")
                assigned_names.add(node.id)
        elif isinstance(node, ast.FunctionDef):
            if node.name.startswith("__"):
                raise ValueError("Privé- en speciale functienamen zijn niet toegestaan.")
            if node.name in RESERVED_NAMES or node.name in BLOCKED_NAMES:
                raise ValueError(f"De functienaam {node.name} is gereserveerd.")
            function_names.add(node.name)
            assigned_names.add(node.name)
        elif isinstance(node, ast.ExceptHandler) and node.name:
            if node.name.startswith("__"):
                raise ValueError("Privé- en speciale namen zijn niet toegestaan.")
            if node.name in RESERVED_NAMES or node.name in BLOCKED_NAMES:
                raise ValueError(f"De uitzonderingsnaam {node.name} is gereserveerd.")
            assigned_names.add(node.name)
        elif isinstance(node, ast.arg):
            if node.arg.startswith("__"):
                raise ValueError("Privé- en speciale parameternamen zijn niet toegestaan.")
            if node.arg in BLOCKED_NAMES:
                raise ValueError(f"De parameternaam {node.arg} is gereserveerd.")
            assigned_names.add(node.arg)
        elif isinstance(node, ast.Import):
            for alias in node.names:
                module_root = alias.name.split(".", 1)[0]
                local_name = alias.asname or module_root
                if not _is_safe_import_name(alias.name):
                    raise ValueError(f"Niet-toegestane import: {alias.name}.")
                if local_name.startswith("__") or local_name in BLOCKED_NAMES:
                    raise ValueError(f"Niet-toegestane importnaam: {local_name}.")
                assigned_names.add(local_name)
        elif isinstance(node, ast.ImportFrom):
            if node.level != 0 or not _is_safe_import_name(node.module):
                raise ValueError(f"Niet-toegestane import: {node.module}.")
            for alias in node.names:
                local_name = alias.asname or alias.name
                if (
                    alias.name == "*"
                    or alias.name in BLOCKED_NAMES
                    or alias.name in BLOCKED_METHOD_NAMES
                    or local_name.startswith("__")
                ):
                    raise ValueError(f"Niet-toegestane importnaam: {alias.name}.")
                assigned_names.add(local_name)
                if alias.name in SAFE_IMPORTED_CALL_NAMES:
                    imported_callable_names.add(local_name)
        elif isinstance(node, ast.Assign) and isinstance(node.value, ast.Lambda):
            for target in node.targets:
                for target_node in ast.walk(target):
                    if isinstance(target_node, ast.Name):
                        function_names.add(target_node.id)
        elif isinstance(node, ast.For):
            collect_target_names(node.target)
        elif isinstance(node, ast.comprehension):
            collect_target_names(node.target)
        elif isinstance(node, ast.Assign):
            for target in node.targets:
                collect_target_names(target)
        elif isinstance(node, ast.AugAssign):
            collect_target_names(node.target)
        elif isinstance(node, ast.Delete):
            for target in node.targets:
                collect_target_names(target)

    allowed_names = RESERVED_NAMES | assigned_names
    for node in nodes:
        if isinstance(node, BLOCKED_AST_NODES):
            raise ValueError(f"Niet-toegestane codeconstructie: {type(node).__name__}.")
        if not isinstance(node, ALLOWED_AST_NODES):
            raise ValueError(f"Niet-toegestane codeconstructie: {type(node).__name__}.")
        if isinstance(node, ast.Attribute) and node.attr.startswith("__"):
            raise ValueError(
                f"Privé- en dunder-attributen zijn niet toegestaan: {node.attr}."
            )
        if isinstance(node, ast.Attribute) and node.attr in BLOCKED_ATTRIBUTE_NAMES:
            raise ValueError(f"Niet-toegestaan attribuut: {node.attr}.")
        if isinstance(node, ast.Name) and node.id not in allowed_names:
            raise ValueError(f"Niet-toegestane naam in code: {node.id}.")
        if isinstance(node, ast.Call):
            function = node.func
            if isinstance(function, ast.Name):
                allowed = function.id in (
                    SAFE_FACTORY_NAMES
                    | SAFE_BUILTIN_NAMES
                    | function_names
                    | imported_callable_names
                )
            elif isinstance(function, ast.Lambda):
                allowed = True
            elif isinstance(function, ast.Attribute):
                if function.attr in BLOCKED_METHOD_NAMES:
                    allowed = False
                else:
                    allowed = not function.attr.startswith("__")
            else:
                allowed = False
            if not allowed:
                name = getattr(function, "id", getattr(function, "attr", type(function).__name__))
                raise ValueError(f"Niet-toegestane functie of methode: {name}.")

    if not tree.body:
        raise ValueError("De AI-code is leeg.")
    return code


def validate_extraction_code(code):
    code = validate_transform_code(code)
    tree = ast.parse(code, mode="exec")
    if (
        len(tree.body) != 1
        or not isinstance(tree.body[0], ast.FunctionDef)
        or tree.body[0].name != "extract_tables"
    ):
        raise ValueError(
            "De AI moet uitsluitend de functie extract_tables(df) teruggeven."
        )
    function = tree.body[0]
    if (
        function.decorator_list
        or function.args.posonlyargs
        or [argument.arg for argument in function.args.args] != ["df"]
        or function.args.vararg
        or function.args.kwarg
        or function.args.kwonlyargs
        or function.args.defaults
        or function.args.kw_defaults
        or any(isinstance(node, (ast.Import, ast.ImportFrom)) for node in ast.walk(tree))
    ):
        raise ValueError(
            "extract_tables(df) mag geen imports of extra parameters bevatten."
        )
    workbook_code_names = {
        "Alignment",
        "Border",
        "CellIsRule",
        "Comment",
        "DataValidation",
        "DefinedName",
        "Font",
        "FormulaRule",
        "NamedStyle",
        "PatternFill",
        "Side",
        "Table",
        "TableStyleInfo",
        "Workbook",
        "openpyxl",
        "wb",
    }
    workbook_code_attributes = {
        "add_table",
        "create_sheet",
        "freeze_panes",
        "conditional_formatting",
        "data_validations",
    }
    if any(
        isinstance(node, ast.Name) and node.id in workbook_code_names
        or isinstance(node, ast.Attribute)
        and node.attr in workbook_code_attributes
        for node in ast.walk(tree)
    ):
        raise ValueError("extract_tables mag geen openpyxl- of werkbladcode bevatten.")
    return code, tree


def _normalize_extracted_tables(tables):
    expected_keys = set(TABLE_SCHEMAS)
    if not isinstance(tables, dict) or set(tables) != expected_keys:
        missing = sorted(expected_keys - set(tables)) if isinstance(tables, dict) else sorted(expected_keys)
        extra = sorted(set(tables) - expected_keys) if isinstance(tables, dict) else []
        raise ValueError(
            f"extract_tables moet exact de zes vereiste sleutels teruggeven; "
            f"ontbreekt: {missing}, onverwacht: {extra}."
        )

    normalized = {}
    for key, schema in TABLE_SCHEMAS.items():
        frame = tables[key]
        if not isinstance(frame, pd.DataFrame):
            raise TypeError(f"tables[{key!r}] moet een pandas.DataFrame zijn.")
        columns = {}
        for column in schema["input_columns"]:
            matching = frame.loc[:, frame.columns == column]
            if matching.shape[1] == 0:
                columns[column] = pd.Series(pd.NA, index=frame.index)
            elif matching.shape[1] == 1:
                columns[column] = matching.iloc[:, 0]
            else:
                columns[column] = (
                    matching.replace(r"^\s*$", np.nan, regex=True)
                    .bfill(axis=1)
                    .iloc[:, 0]
                )
        normalized[key] = pd.DataFrame(columns, index=frame.index)
    return normalized


class _ExtractionFrame(pd.DataFrame):
    @property
    def _constructor(self):
        return _ExtractionFrame

    def __getitem__(self, key):
        if isinstance(key, (list, tuple, pd.Index, np.ndarray)):
            labels = list(key)
            if labels and not any(
                isinstance(label, (bool, np.bool_)) for label in labels
            ):
                missing = [label for label in labels if label not in self.columns]
                if missing:
                    return self.reindex(columns=labels)
        return super().__getitem__(key)


def execute_extraction_code(frame, code, normalize=True):
    code, tree = validate_extraction_code(strip_safe_imports(code))
    source_frame = _ExtractionFrame(frame.copy())
    source_frame.columns = [
        " ".join(column.replace("\xa0", " ").split())
        if isinstance(column, str)
        else column
        for column in source_frame.columns
    ]
    existing_names = {
        node.id for node in ast.walk(tree) if isinstance(node, ast.Name)
    }
    tree = _BoundWhileLoops(existing_names).visit(tree)
    ast.fix_missing_locations(tree)
    safe_builtins = {
        "abs": abs,
        "all": all,
        "any": any,
        "bool": bool,
        "dict": dict,
        "enumerate": enumerate,
        "float": float,
        "int": int,
        "isinstance": isinstance,
        "len": len,
        "list": list,
        "max": max,
        "min": min,
        "range": _bounded_range,
        "round": round,
        "set": set,
        "sorted": sorted,
        "str": str,
        "sum": sum,
        "tuple": tuple,
        "zip": zip,
    }
    namespace = {
        "__builtins__": safe_builtins,
        "df": source_frame,
        "np": np,
        "pd": pd,
    }
    try:
        exec(compile(tree, "<AI extract_tables>", "exec"), namespace, namespace)
        extractor = namespace["extract_tables"]
        extracted = extractor(source_frame)
    except Exception as exc:
        ai_frame = next(
            (
                tb_frame
                for tb_frame in reversed(traceback.extract_tb(exc.__traceback__))
                if tb_frame.filename == "<AI extract_tables>"
            ),
            None,
        )
        if ai_frame is not None and 0 < ai_frame.lineno <= len(code.splitlines()):
            bad_line = code.splitlines()[ai_frame.lineno - 1].strip()
            message = (
                f"{type(exc).__name__} op regel {ai_frame.lineno} "
                f"({bad_line}): {exc}"
            )
        else:
            message = f"{type(exc).__name__}: {exc}"
        raise ValueError(message) from exc
    if normalize:
        return _normalize_extracted_tables(extracted)
    return _validate_custom_tables(extracted)


def _excel_safe_value(value):
    if isinstance(value, np.generic):
        value = value.item()
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    try:
        is_missing = pd.isna(value)
    except (TypeError, ValueError):
        return value
    if isinstance(is_missing, (bool, np.bool_)) and is_missing:
        return None
    return value


def _formula_for_table_cell(table_key, column):
    formulas = {
        ("Bedrijven", "Aantal contactpersonen (auto)"):
            "=COUNTIF(tblContactpersonen[Klantnummer],"
            "tblBedrijven[[#This Row],[Klantnummer]])",
        ("Bedrijven", "Laatste contact (auto)"):
            '=IF(SUMPRODUCT(MAX((tblContact[Klantnummer]='
            'tblBedrijven[[#This Row],[Klantnummer]])*tblContact[Datum]))=0,"",'
            "SUMPRODUCT(MAX((tblContact[Klantnummer]="
            "tblBedrijven[[#This Row],[Klantnummer]])*tblContact[Datum])))",
        ("Contactpersonen", "Bedrijfsnaam (auto)"):
            '=IFERROR(INDEX(tblBedrijven[Bedrijfsnaam],MATCH('
            'tblContactpersonen[[#This Row],[Klantnummer]],'
            'tblBedrijven[Klantnummer],0)),"onbekend klantnummer")',
        ("Contactpersonen", "Open bedrijf"):
            '=IFERROR(HYPERLINK("#Bedrijven!A"&(MATCH('
            "tblContactpersonen[[#This Row],[Klantnummer]],"
            'tblBedrijven[Klantnummer],0)+1),"Open bedrijf"),"")',
        ("Contactmomenten", "Bedrijfsnaam (auto)"):
            '=IFERROR(INDEX(tblBedrijven[Bedrijfsnaam],MATCH('
            'tblContact[[#This Row],[Klantnummer]],'
            'tblBedrijven[Klantnummer],0)),"onbekend klantnummer")',
        ("Contactmomenten", "Open bedrijf"):
            '=IFERROR(HYPERLINK("#Bedrijven!A"&(MATCH('
            "tblContact[[#This Row],[Klantnummer]],"
            'tblBedrijven[Klantnummer],0)+1),"Open bedrijf"),"")',
        ("Gewassen", "Bedrijfsnaam (auto)"):
            '=IFERROR(INDEX(tblBedrijven[Bedrijfsnaam],MATCH('
            'tblGewassen[[#This Row],[Klantnummer]],'
            'tblBedrijven[Klantnummer],0)),"onbekend klantnummer")',
        ("Activiteiten", "Bedrijfsnaam (auto)"):
            '=IFERROR(INDEX(tblBedrijven[Bedrijfsnaam],MATCH('
            'tblActiviteiten[[#This Row],[Klantnummer]],'
            'tblBedrijven[Klantnummer],0)),"onbekend klantnummer")',
        ("Activiteiten", "Open bedrijf"):
            '=IFERROR(HYPERLINK("#Bedrijven!A"&(MATCH('
            "tblActiviteiten[[#This Row],[Klantnummer]],"
            'tblBedrijven[Klantnummer],0)+1),"Open bedrijf"),"")',
    }
    return formulas.get((table_key, column))


def _style_header_row(worksheet, row=1):
    header_fill = PatternFill(fill_type="solid", fgColor="FF1F4E78")
    header_font = Font(bold=True, color="FFFFFFFF")
    for cell in worksheet[row]:
        if cell.value is not None:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    worksheet.row_dimensions[row].height = 30


def _add_data_table(sheet, key, frame):
    schema = TABLE_SCHEMAS[key]
    columns = schema["columns"]
    sheet.append(columns)
    for input_row in frame.itertuples(index=False, name=None):
        values = dict(zip(schema["input_columns"], input_row))
        row_values = []
        for column in columns:
            formula = _formula_for_table_cell(key, column)
            row_values.append(
                formula if formula is not None else _excel_safe_value(values.get(column))
            )
        sheet.append(row_values)

    if len(frame) == 0:
        sheet.append(
            [
                _formula_for_table_cell(key, column)
                or None
                for column in columns
            ]
        )

    _style_header_row(sheet)
    last_column = get_column_letter(len(columns))
    table = Table(
        displayName=schema["name"],
        ref=f"A1:{last_column}{sheet.max_row}",
    )
    table.tableStyleInfo = TableStyleInfo(
        name=schema["style"],
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    sheet.add_table(table)
    sheet.freeze_panes = "A2"
    sheet.sheet_view.showGridLines = False

    formula_columns = [
        index
        for index, column in enumerate(columns, start=1)
        if _formula_for_table_cell(key, column) is not None
    ]
    formula_fill = PatternFill(fill_type="solid", fgColor="FFEDEDED")
    for column in formula_columns:
        for row in range(2, max(2, sheet.max_row + 1)):
            sheet.cell(row=row, column=column).fill = formula_fill
    for index, column in enumerate(columns, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = min(
            max(14, len(column) + 2), 34
        )


def _add_list_sheet(workbook, sheet):
    for column, (defined_name, (header, values)) in enumerate(
        LIST_DEFINITIONS.items(), start=1
    ):
        letter = get_column_letter(column)
        sheet.cell(row=1, column=column, value=header)
        for row, value in enumerate(values, start=2):
            sheet.cell(row=row, column=column, value=value)
        workbook.defined_names.add(
            DefinedName(
                defined_name,
                attr_text=f"'Lijsten'!${letter}$2:${letter}${len(values) + 1}",
            )
        )
        sheet.column_dimensions[letter].width = max(
            len(header), max(len(value) for value in values)
        ) + 2
    _style_header_row(sheet)
    sheet.sheet_view.showGridLines = False


def _add_list_validation(sheet, column, defined_name, last_row=10000):
    validation = DataValidation(
        type="list",
        formula1=f"={defined_name}",
        allow_blank=True,
        showErrorMessage=True,
    )
    sheet.add_data_validation(validation)
    validation.add(f"{column}2:{column}{last_row}")


def _add_cell_list_validation(sheet, cell, defined_name):
    validation = DataValidation(
        type="list",
        formula1=f"={defined_name}",
        allow_blank=True,
        showErrorMessage=True,
    )
    sheet.add_data_validation(validation)
    validation.add(cell)


def _add_data_validations(workbook):
    list_columns = {
        "Bedrijven": {
            "C": "lijst_Rechtsvorm",
            "D": "lijst_Type",
            "E": "lijst_Gewas",
            "F": "lijst_Status",
            "L": "lijst_Land",
            "N": "lijst_LTO",
            "Q": "lijst_Intern",
            "R": "lijst_Verzendwijze",
            "U": "lijst_Intern",
        },
        "Contactpersonen": {
            "C": "lijst_JaNee",
            "D": "lijst_Aanhef",
            "L": "lijst_JaNee",
            "M": "lijst_Persoonstatus",
        },
        "Contactmomenten": {
            "E": "lijst_Contactsoort",
            "F": "lijst_Intern",
            "J": "lijst_JaNee",
        },
        "Gewassen": {"C": "lijst_Gewas", "E": "lijst_Teelt"},
        "Activiteiten": {"C": "lijst_Soort", "G": "lijst_Rol"},
    }
    for sheet_name, columns in list_columns.items():
        worksheet = workbook[sheet_name]
        for column, defined_name in columns.items():
            _add_list_validation(worksheet, column, defined_name)

    email_validation = DataValidation(
        type="custom",
        formula1=(
            '=AND(ISNUMBER(SEARCH("@",K2)),ISERROR(SEARCH(";",K2)),'
            'ISERROR(SEARCH(" ",K2)))'
        ),
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="Ongeldig e-mailadres",
        error="Vul één e-mailadres in zonder spaties of puntkomma's.",
    )
    workbook["Contactpersonen"].add_data_validation(email_validation)
    email_validation.add("K2:K10000")


def _add_conditional_formatting(workbook):
    duplicate_fill = PatternFill(fill_type="solid", fgColor="FFFF7C80")
    workbook["Bedrijven"].conditional_formatting.add(
        "A2:A3000",
        FormulaRule(
            formula=['AND(A2<>"",COUNTIF($A$2:$A$3000,A2)>1)'],
            fill=duplicate_fill,
        ),
    )

    red_fill = PatternFill(fill_type="solid", fgColor="FFF8CBAD")
    orange_fill = PatternFill(fill_type="solid", fgColor="FFFFE699")
    contact_sheet = workbook["Contactmomenten"]
    contact_sheet.conditional_formatting.add(
        "A2:K10000",
        FormulaRule(
            formula=['AND($J2="Nee",$I2<>"",$I2<TODAY())'],
            fill=red_fill,
            stopIfTrue=True,
        ),
    )
    contact_sheet.conditional_formatting.add(
        "A2:K10000",
        FormulaRule(
            formula=['AND($J2="Nee",$I2<>"",$I2<=TODAY()+7)'],
            fill=orange_fill,
        ),
    )
    workbook["Zoeken"].conditional_formatting.add(
        "A7:M31",
        FormulaRule(
            formula=['AND(LEFT($J7,4)="Open",$K7<>"",$K7<TODAY())'],
            fill=red_fill,
            stopIfTrue=True,
        ),
    )
    workbook["Zoeken"].conditional_formatting.add(
        "A7:M31",
        FormulaRule(
            formula=['AND(LEFT($J7,4)="Open",$K7<>"",$K7<=TODAY()+7)'],
            fill=orange_fill,
        ),
    )


def _add_help_sheet(sheet):
    sheet["A1"] = "Excel 2.0 - bedrijven en klantcontact"
    sheet["A1"].font = Font(size=16, bold=True, color="FFFFFFFF")
    sheet["A1"].fill = PatternFill(fill_type="solid", fgColor="FF1F4E78")
    sheet.merge_cells("A1:F1")
    sections = [
        (
            "Werken met de tabbladen",
            "Bedrijven bevat de klantkaart. Contactpersonen, Contactmomenten, "
            "Gewassen en Activiteiten zijn gekoppeld via Klantnummer. Archief bevat "
            "activiteiten van vóór 2022. Gebruik Zoeken voor snelle bedrijfs- en "
            "contactactie-informatie; Cijfers toont totalen en aandachtspunten.",
        ),
        (
            "Bedrijf toevoegen",
            "Voeg een bedrijf toe op de eerstvolgende lege rij van Bedrijven. Gebruik "
            "de keuzelijsten waar die beschikbaar zijn. Gebruik het unieke Klantnummer "
            "ook voor contactpersonen, contactmomenten, gewassen en activiteiten. "
            "Grijze kolommen worden automatisch berekend en zijn niet bedoeld om te wijzigen.",
        ),
        (
            "Status en verhuizing",
            "Verwijder bedrijven niet. Pas bij stoppen of opheffen de Status aan. "
            "Werk bij een verhuizing het adres, de postcode, plaats en eventueel Land bij; "
            "laat de bestaande klantrelaties intact.",
        ),
        (
            "Acties",
            "Rode regels zijn verlopen open acties; oranje regels verlopen binnen zeven dagen. "
            "Werk de actie af door Afgerond op Ja te zetten of de Actie vóór-datum en "
            "Vervolgactie bij te werken.",
        ),
        (
            "Invulafspraken",
            "Gebruik één e-mailadres per contactpersoon. Vul Ja/Nee-keuzes via de lijst in. "
            "Vermeld datums als Excel-datums en gebruik geen samengevoegde cellen in de datatabellen.",
        ),
        (
            "Privacy",
            "Neem geen bankrekeningnummers, BSN-nummers, wachtwoorden of geboortedata op. "
            "Deel alleen zakelijke contactgegevens die voor het klantbeheer nodig zijn.",
        ),
    ]
    row = 3
    for heading, description in sections:
        sheet.cell(row=row, column=1, value=heading).font = Font(bold=True, color="FF1F4E78")
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        sheet.cell(row=row + 1, column=1, value=description)
        sheet.merge_cells(
            start_row=row + 1, start_column=1, end_row=row + 1, end_column=6
        )
        sheet.cell(row=row + 1, column=1).alignment = Alignment(
            vertical="top", wrap_text=True
        )
        sheet.row_dimensions[row + 1].height = 42
        row += 3
    sheet.column_dimensions["A"].width = 28
    for column in "BCDEF":
        sheet.column_dimensions[column].width = 18
    sheet.sheet_view.showGridLines = False


def _add_input_form(sheet, title, description, table_key, validation_columns):
    schema = TABLE_SCHEMAS[table_key]
    sheet["A1"] = title
    sheet["A1"].font = Font(size=16, bold=True, color="FFFFFFFF")
    sheet["A1"].fill = PatternFill(fill_type="solid", fgColor="FF1F4E78")
    sheet.merge_cells("A1:D1")
    sheet["A3"] = description
    sheet.merge_cells("A3:D3")
    sheet["A3"].alignment = Alignment(wrap_text=True, vertical="top")
    sheet.row_dimensions[3].height = 36
    sheet["A4"] = "Veld"
    sheet["B4"] = "Waarde"
    sheet["D4"] = "Opmerking"
    _style_header_row(sheet, 4)

    input_column_indexes = {
        column: index for index, column in enumerate(schema["columns"], start=1)
    }
    for row, column in enumerate(schema["input_columns"], start=5):
        sheet.cell(row=row, column=1, value=column)
        input_cell = sheet.cell(row=row, column=2)
        input_cell.fill = PatternFill(fill_type="solid", fgColor="FFFFF2CC")
        input_cell.border = Border(
            left=Side(style="thin", color="FFD9E2F3"),
            right=Side(style="thin", color="FFD9E2F3"),
            top=Side(style="thin", color="FFD9E2F3"),
            bottom=Side(style="thin", color="FFD9E2F3"),
        )
        if "datum" in column.lower() or "gewijzigd" in column.lower():
            input_cell.number_format = "dd-mm-yyyy"
        if column in validation_columns:
            _add_cell_list_validation(sheet, f"B{row}", validation_columns[column])
        sheet.cell(row=row, column=4, value="Verplicht" if column in ("Klantnummer", "Bedrijfsnaam", "Datum") else "")

    first_row = 5
    last_row = first_row + len(schema["input_columns"]) - 1
    sheet.cell(
        row=first_row,
        column=3,
        value="Vul de gele velden in en kopieer daarna de waarden naar de eerstvolgende lege rij in de opslagtabel.",
    ).alignment = Alignment(wrap_text=True, vertical="top")
    sheet.merge_cells(start_row=first_row, start_column=3, end_row=last_row, end_column=3)
    sheet.cell(row=first_row, column=3).fill = PatternFill(fill_type="solid", fgColor="FFF2F2F2")
    sheet.cell(row=first_row, column=3).alignment = Alignment(wrap_text=True, vertical="top")

    sheet.cell(
        row=last_row + 2,
        column=1,
        value=f'=HYPERLINK("#{table_key}!A1","Open opslagtabblad: {table_key}")',
    )
    sheet.cell(row=last_row + 2, column=1).font = Font(color="FF0563C1", underline="single")
    sheet.freeze_panes = "B5"
    sheet.sheet_view.showGridLines = False
    sheet.column_dimensions["A"].width = 30
    sheet.column_dimensions["B"].width = 34
    sheet.column_dimensions["C"].width = 34
    sheet.column_dimensions["D"].width = 18

    email_row = next(
        (row for row, column in enumerate(schema["input_columns"], start=5) if column == "E-mail algemeen"),
        None,
    )
    if email_row is not None:
        email_validation = DataValidation(
            type="custom",
            formula1=(
                f'=AND(ISNUMBER(SEARCH("@",B{email_row})),'
                f'ISERROR(SEARCH(";",B{email_row})),'
                f'ISERROR(SEARCH(" ",B{email_row})))'
            ),
            allow_blank=True,
            showErrorMessage=True,
            errorTitle="Ongeldig e-mailadres",
            error="Vul één e-mailadres in zonder spaties of puntkomma's.",
        )
        sheet.add_data_validation(email_validation)
        email_validation.add(f"B{email_row}")


def _add_input_forms(workbook):
    _add_input_form(
        workbook["Voeg een nieuw bedrijf toe"],
        "Nieuw bedrijf registreren",
        "Vul één nieuw bedrijf in. Gebruik daarna de link onderaan om de gegevens naar Bedrijven over te nemen.",
        "Bedrijven",
        {
            "Rechtsvorm": "lijst_Rechtsvorm",
            "Type": "lijst_Type",
            "Hoofdgewas": "lijst_Gewas",
            "Status": "lijst_Status",
            "Land": "lijst_Land",
            "LTO-organisatie": "lijst_LTO",
            "Intern contact": "lijst_Intern",
            "Verzendwijze": "lijst_Verzendwijze",
        },
    )
    _add_input_form(
        workbook["Registreer contactmoment"],
        "Contactmoment registreren",
        "Vul één contactmoment in. Gebruik daarna de link onderaan om de gegevens naar Contactmomenten over te nemen.",
        "Contactmomenten",
        {
            "Soort": "lijst_Contactsoort",
            "Medewerker": "lijst_Intern",
            "Afgerond": "lijst_JaNee",
        },
    )


def _add_quick_overview(sheet):
    headers = [
        "Bedrijfsnaam",
        "Plaats",
        "Telefoon bedrijf",
        "Hoofdcontact",
        "Mobiel",
        "E-mail",
        "Hoofdgewas",
        "Status",
        "_rij",
        "_zoek",
    ]
    sheet.append(headers)
    for row in range(2, 3002):
        index = row - 1
        formulas = [
            f'=IFERROR(IF(INDEX(tblBedrijven[Bedrijfsnaam],{index})="","",'
            f"INDEX(tblBedrijven[Bedrijfsnaam],{index})),\"\")",
            f'=IFERROR(IF(INDEX(tblBedrijven[Plaats],{index})="","",'
            f"INDEX(tblBedrijven[Plaats],{index})),\"\")",
            f'=IFERROR(IF(INDEX(tblBedrijven[Telefoon],{index})="","",'
            f"INDEX(tblBedrijven[Telefoon],{index})),\"\")",
            f'=IF($I{row}="","",TRIM(INDEX(tblContactpersonen[Voornaam],$I{row})'
            f'&" "&INDEX(tblContactpersonen[Tussenvoegsel],$I{row})'
            f'&" "&INDEX(tblContactpersonen[Achternaam],$I{row})))',
            f'=IF($I{row}="","",IF(INDEX(tblContactpersonen[Mobiel],$I{row})="","",'
            f"INDEX(tblContactpersonen[Mobiel],$I{row})))",
            f'=IF($I{row}="","",IF(INDEX(tblContactpersonen[E-mail],$I{row})="","",'
            f"INDEX(tblContactpersonen[E-mail],$I{row})))",
            f'=IFERROR(IF(INDEX(tblBedrijven[Hoofdgewas],{index})="","",'
            f"INDEX(tblBedrijven[Hoofdgewas],{index})),\"\")",
            f'=IFERROR(IF(INDEX(tblBedrijven[Status],{index})="","",'
            f"INDEX(tblBedrijven[Status],{index})),\"\")",
            f'=IFERROR(IFERROR(MATCH(1,INDEX((tblContactpersonen[Klantnummer]='
            f"INDEX(tblBedrijven[Klantnummer],{index}))*"
            '(tblContactpersonen[Hoofdcontact]="Ja"),0),0),'
            f"MATCH(INDEX(tblBedrijven[Klantnummer],{index}),"
            'tblContactpersonen[Klantnummer],0)),"")',
            (
                f'=IF(AND(Zoeken!$B$3<>"",A{row}<>"",'
                f'ISNUMBER(SEARCH(Zoeken!$B$3,A{row}&" "&D{row}&" "&B{row}))),1,0)'
                if row == 2
                else f"=J{row - 1}+IF(AND(Zoeken!$B$3<>\"\",A{row}<>\"\","
                f'ISNUMBER(SEARCH(Zoeken!$B$3,A{row}&" "&D{row}&" "&B{row}))),1,0)'
            ),
        ]
        for column, formula in enumerate(formulas, start=1):
            sheet.cell(row=row, column=column, value=formula)
    _style_header_row(sheet)
    sheet.freeze_panes = "B2"
    sheet.sheet_view.showGridLines = False
    for index, header in enumerate(headers, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = min(
            max(14, len(header) + 2), 28
        )
    formula_fill = PatternFill(fill_type="solid", fgColor="FFEDEDED")
    for row in range(2, 3002):
        for column in range(1, 11):
            sheet.cell(row=row, column=column).fill = formula_fill


def _add_search_sheet(sheet):
    sheet["A3"] = "Typ een (deel van een) bedrijfsnaam, persoon of plaats:"
    sheet["B3"] = "Enkhuizen"
    sheet["B3"].fill = PatternFill(fill_type="solid", fgColor="FFFFF2CC")
    sheet["D3"] = (
        '=MAX(\'Snel overzicht\'!$J$2:$J$3001)&" gevonden (max. 25 getoond)"'
    )
    sheet["A4"] = (
        '=HYPERLINK("#Contactmomenten!A"&(ROWS(tblContact[Datum])+2),'
        '">> Nieuwe notitie of terugbelactie vastleggen")'
    )
    headers = [
        "Bedrijfsnaam",
        "Plaats",
        "Telefoon bedrijf",
        "Hoofdcontact",
        "Mobiel",
        "E-mail",
        "Status",
        "Laatste contact",
        "Onderwerp",
        "Actie",
        "Actie vóór",
        "Contactmoment",
        "Bedrijf",
        "_rij",
        "_klantnr",
        "_datum",
        "_cmrij",
    ]
    for column, header in enumerate(headers, start=1):
        sheet.cell(row=6, column=column, value=header)
    quick_columns = {"A": "A", "B": "B", "C": "C", "D": "D", "E": "E", "F": "F", "G": "H"}
    for row in range(7, 32):
        index = row - 6
        sheet.cell(
            row=row,
            column=14,
            value=(
                f'=IFERROR(MATCH({index},'
                "'Snel overzicht'!$J$2:$J$3001,0),\"\")"
            ),
        )
        sheet.cell(
            row=row,
            column=15,
            value=f'=IF($N{row}="","",INDEX(tblBedrijven[Klantnummer],$N{row}))',
        )
        sheet.cell(
            row=row,
            column=16,
            value=f'=IF($N{row}="","",SUMPRODUCT(MAX((tblContact[Klantnummer]=$O{row})*tblContact[Datum])))',
        )
        sheet.cell(
            row=row,
            column=17,
            value=(
                f'=IF(OR($N{row}="",$P{row}=0),"",MATCH(1,'
                f"INDEX((tblContact[Klantnummer]=$O{row})*"
                f"(tblContact[Datum]=$P{row}),0),0))"
            ),
        )
        for destination_column, source_column in quick_columns.items():
            sheet[f"{destination_column}{row}"] = (
                f'=IF($N{row}="","",INDEX(\'Snel overzicht\'!'
                f"${source_column}$2:${source_column}$3001,$N{row}))"
            )
        sheet[f"H{row}"] = (
            f'=IF($Q{row}="","",INDEX(tblContact[Datum],$Q{row}))'
        )
        sheet[f"I{row}"] = (
            f'=IF($Q{row}="","",INDEX(tblContact[Onderwerp / samenvatting],$Q{row}))'
        )
        sheet[f"J{row}"] = (
            f'=IF($N{row}="","",IF($Q{row}="","Geen contact",'
            f'IF(INDEX(tblContact[Afgerond],$Q{row})="Nee",'
            f'"Open: "&INDEX(tblContact[Vervolgactie],$Q{row}),"Afgerond")))'
        )
        sheet[f"K{row}"] = (
            f'=IF($Q{row}="","",IF(INDEX(tblContact[Actie vóór],$Q{row})="",'
            f'"",INDEX(tblContact[Actie vóór],$Q{row})))'
        )
        sheet[f"L{row}"] = (
            f'=IF($Q{row}="","",HYPERLINK("#Contactmomenten!J"&($Q{row}+1),'
            f'IF(INDEX(tblContact[Afgerond],$Q{row})="Nee","Afsluiten","Bekijken")))'
        )
        sheet[f"M{row}"] = (
            f'=IF($N{row}="","",HYPERLINK("#Bedrijven!A"&($N{row}+1),"Open bedrijf"))'
        )
    _style_header_row(sheet, 6)
    sheet.freeze_panes = "B7"
    sheet.sheet_view.showGridLines = False
    formula_fill = PatternFill(fill_type="solid", fgColor="FFEDEDED")
    for cell in (sheet["A4"], sheet["D3"]):
        cell.fill = formula_fill
    for row in range(7, 32):
        for column in range(1, len(headers) + 1):
            sheet.cell(row=row, column=column).fill = formula_fill
    for column, header in enumerate(headers, start=1):
        sheet.column_dimensions[get_column_letter(column)].width = min(
            max(12, len(header) + 2), 26
        )


def _add_kpi_sheet(sheet):
    sheet["A1"] = "Cijfers"
    sheet["A1"].font = Font(size=16, bold=True, color="FF1F4E78")
    row = 3

    def add_section(title):
        nonlocal row
        sheet.cell(row=row, column=1, value=title).font = Font(bold=True)
        row += 1

    def add_metric(label, formula):
        nonlocal row
        sheet.cell(row=row, column=1, value=label)
        sheet.cell(row=row, column=2, value=formula)
        row += 1

    add_section("Bedrijven per status")
    for status in LIST_DEFINITIONS["lijst_Status"][1]:
        add_metric(
            status,
            f'=COUNTIF(tblBedrijven[Status],"{status}")',
        )
    add_metric("Totaal", "=ROWS(tblBedrijven[Klantnummer])")

    row += 1
    add_section("Actieve bedrijven per hoofdgewas")
    for crop in LIST_DEFINITIONS["lijst_Gewas"][1]:
        add_metric(
            crop,
            f'=COUNTIFS(tblBedrijven[Hoofdgewas],"{crop}",tblBedrijven[Status],"Actief")',
        )

    row += 1
    add_section("Acties")
    add_metric("Open acties", '=COUNTIF(tblContact[Afgerond],"Nee")')
    add_metric(
        "Waarvan te laat",
        '=COUNTIFS(tblContact[Afgerond],"Nee",tblContact[Actie vóór],"<"&TODAY())',
    )
    add_metric(
        "Waarvan binnen 7 dagen",
        '=COUNTIFS(tblContact[Afgerond],"Nee",tblContact[Actie vóór],">="&TODAY(),'
        'tblContact[Actie vóór],"<="&TODAY()+7)',
    )
    add_metric(
        "Contactmomenten deze maand",
        '=COUNTIFS(tblContact[Datum],">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1))',
    )

    row += 1
    add_section("Ontbrekende gegevens")
    add_metric("Zonder telefoon", "=COUNTBLANK(tblBedrijven[Telefoon])")
    add_metric(
        "Zonder contactpersoon",
        "=COUNTIF(tblBedrijven[Aantal contactpersonen (auto)],0)",
    )
    add_metric(
        "Contactpersonen zonder mobiel én zonder e-mail",
        '=SUMPRODUCT((tblContactpersonen[Mobiel]="")*(tblContactpersonen[E-mail]=""))',
    )
    add_metric(
        "Onbekend klantnummer",
        '=COUNTIF(tblContactpersonen[Bedrijfsnaam (auto)],"onbekend klantnummer")',
    )
    add_metric(
        "Dubbele klantnummers",
        "=SUMPRODUCT(--(COUNTIF(tblBedrijven[Klantnummer],"
        "tblBedrijven[Klantnummer])>1))",
    )
    sheet.column_dimensions["A"].width = 48
    sheet.column_dimensions["B"].width = 22
    for row_number in range(1, row):
        sheet.cell(row=row_number, column=2).fill = PatternFill(
            fill_type="solid", fgColor="FFEDEDED"
        )
    sheet.freeze_panes = "A3"
    sheet.sheet_view.showGridLines = False


ERROR_CONTROL_COLUMNS = (
    "Tabblad",
    "Rijnummer",
    "Klantnummer",
    "Kolom",
    "Huidige waarde",
    "Ernst",
    "Omschrijving fout",
    "Advies oplossing",
)

ERROR_SEVERITY_FILLS = {
    "Fout": "FFFFC7CE",
    "Waarschuwing": "FFFFE699",
    "OK": "FFC6EFCE",
}

# Kolommen met een dropdown-keuzelijst (kolom -> defined name in LIST_DEFINITIONS).
ERROR_DROPDOWN_COLUMNS = {
    "Bedrijven": {
        "Rechtsvorm": "lijst_Rechtsvorm",
        "Type": "lijst_Type",
        "Hoofdgewas": "lijst_Gewas",
        "Status": "lijst_Status",
        "Land": "lijst_Land",
        "LTO-organisatie": "lijst_LTO",
        "Intern contact": "lijst_Intern",
        "Verzendwijze": "lijst_Verzendwijze",
    },
    "Contactpersonen": {
        "Hoofdcontact": "lijst_JaNee",
        "Aanhef": "lijst_Aanhef",
        "Nieuwsbrief (toestemming)": "lijst_JaNee",
        "Status": "lijst_Persoonstatus",
    },
    "Contactmomenten": {
        "Soort": "lijst_Contactsoort",
        "Medewerker": "lijst_Intern",
        "Afgerond": "lijst_JaNee",
    },
    "Gewassen": {"Gewas": "lijst_Gewas", "Teelt": "lijst_Teelt"},
    "Activiteiten": {"Soort": "lijst_Soort", "Rol": "lijst_Rol"},
    "Archief": {"Soort": "lijst_Soort", "Rol": "lijst_Rol"},
}

ERROR_EMAIL_COLUMNS = {
    "Bedrijven": ["E-mail algemeen"],
    "Contactpersonen": ["E-mail"],
}

ERROR_DATE_COLUMNS = {
    "Bedrijven": ["Laatst gewijzigd"],
    "Contactmomenten": ["Datum", "Actie vóór"],
    "Activiteiten": ["Startdatum", "Einddatum / opgezegd per"],
    "Archief": ["Jaar"],
}

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
_POSTCODE_RE = re.compile(r"^\d{4}\s?[A-Za-z]{2}$")
_KVK_RE = re.compile(r"^\d{8}$")


def _is_empty_value(value):
    if value is None or pd.isna(value):
        return True
    return isinstance(value, str) and not value.strip()


def _is_valid_date_value(value):
    if _is_empty_value(value):
        return True
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, np.integer)):
        return 1900 <= int(value) <= 2100
    if isinstance(value, (float, np.floating)):
        return False
    text = str(value).strip()
    if re.fullmatch(r"\d{4}", text):
        return 1900 <= int(text) <= 2100
    if text.isdigit():
        return False
    try:
        parsed = pd.to_datetime(text, errors="coerce", format="%Y-%m-%d")
        if pd.isna(parsed):
            parsed = pd.to_datetime(text, errors="coerce", dayfirst=True)
    except (ValueError, TypeError):
        return False
    return pd.notna(parsed)


def build_error_control_table(tables):
    """Deterministische foutcontrole over de zes doeltabbladen (recommended-modus)."""
    rows = []

    def add(tabblad, excel_row, klantnummer, kolom, waarde, ernst, omschrijving, advies):
        rows.append(
            {
                "Tabblad": tabblad,
                "Rijnummer": excel_row,
                "Klantnummer": klantnummer,
                "Kolom": kolom,
                "Huidige waarde": "(leeg)" if _is_empty_value(waarde) else str(waarde),
                "Ernst": ernst,
                "Omschrijving fout": omschrijving,
                "Advies oplossing": advies,
            }
        )

    bedrijven = tables.get("Bedrijven")
    if not isinstance(bedrijven, pd.DataFrame):
        bedrijven = pd.DataFrame()

    valid_klantnummers = set()
    seen_klantnummers = set()
    for index, row in bedrijven.iterrows():
        excel_row = index + 2
        klantnummer_raw = row.get("Klantnummer")
        klantnummer = "" if _is_empty_value(klantnummer_raw) else str(klantnummer_raw).strip()
        if not klantnummer:
            add(
                "Bedrijven", excel_row, "Onbekend", "Klantnummer", klantnummer_raw,
                "Fout", "Ontbrekend Klantnummer in het tabblad Bedrijven.",
                "Vul een uniek klantnummer in dat overeenkomt met het tabblad Bedrijven, "
                "of verwijder lege spookrijen.",
            )
        else:
            valid_klantnummers.add(klantnummer)
            if klantnummer in seen_klantnummers:
                add(
                    "Bedrijven", excel_row, klantnummer, "Klantnummer", klantnummer_raw,
                    "Fout", f"Dubbel Klantnummer {klantnummer} in het tabblad Bedrijven.",
                    "Controleer of dit bedrijf dubbel in het bronbestand staat en voeg "
                    "de gegevens samen tot één hoofdrecord.",
                )
            else:
                seen_klantnummers.add(klantnummer)
        if _is_empty_value(row.get("Bedrijfsnaam")):
            add(
                "Bedrijven", excel_row, klantnummer or "Onbekend", "Bedrijfsnaam",
                row.get("Bedrijfsnaam"), "Fout", "Ontbrekende Bedrijfsnaam in Bedrijven.",
                "Vul de ontbrekende bedrijfsnaam aan vanuit het bronbestand of de KvK-gegevens.",
            )

    seen_emails = set()
    for table_key in TABLE_SCHEMAS:
        frame = tables.get(table_key)
        if not isinstance(frame, pd.DataFrame):
            continue
        dropdowns = ERROR_DROPDOWN_COLUMNS.get(table_key, {})
        email_columns = ERROR_EMAIL_COLUMNS.get(table_key, [])
        date_columns = ERROR_DATE_COLUMNS.get(table_key, [])
        for index, row in frame.iterrows():
            excel_row = index + 2
            klantnummer_raw = row.get("Klantnummer")
            klantnummer = "" if _is_empty_value(klantnummer_raw) else str(klantnummer_raw).strip()
            klant_display = klantnummer or "Onbekend"

            if table_key != "Bedrijven" and klantnummer and klantnummer not in valid_klantnummers:
                add(
                    table_key, excel_row, klantnummer, "Klantnummer", klantnummer_raw,
                    "Fout",
                    f"Weesrecord: Klantnummer {klantnummer} komt niet voor in Bedrijven.",
                    "Voeg dit klantnummer eerst toe aan het tabblad Bedrijven of "
                    "corrigeer het klantnummer op deze rij.",
                )
            if table_key == "Contactpersonen" and _is_empty_value(row.get("Achternaam")):
                add(
                    table_key, excel_row, klant_display, "Achternaam", row.get("Achternaam"),
                    "Fout", "Ontbrekende Achternaam in Contactpersonen.",
                    "Vul de ontbrekende achternaam aan vanuit het bronbestand.",
                )

            for column, defined_name in dropdowns.items():
                value = row.get(column)
                if _is_empty_value(value):
                    continue
                allowed = LIST_DEFINITIONS[defined_name][1]
                if str(value).strip() not in allowed:
                    add(
                        table_key, excel_row, klant_display, column, value,
                        "Waarschuwing",
                        f"Ongeldige keuzelijstwaarde '{value}' voor kolom '{column}'.",
                        "Kies een geldige waarde uit de dropdownlijst op het tabblad "
                        "Lijsten (huidige waarde wijkt af van de standaardlijst).",
                    )

            for column in email_columns:
                value = row.get(column)
                if _is_empty_value(value):
                    continue
                text = str(value).strip()
                if not _EMAIL_RE.match(text):
                    add(
                        table_key, excel_row, klant_display, column, value,
                        "Waarschuwing", f"Ongeldig e-mailadres '{text}'.",
                        "Corrigeer het e-mailadres naar het formaat 'naam@domein.nl' "
                        "(één @ met een geldig domein erachter).",
                    )
                elif table_key == "Contactpersonen":
                    normalized = text.lower()
                    if normalized in seen_emails:
                        add(
                            table_key, excel_row, klant_display, column, value,
                            "Waarschuwing",
                            f"Dubbel e-mailadres '{text}' in Contactpersonen.",
                            "Controleer of dit bedrijf dubbel in het bronbestand staat en "
                            "voeg de gegevens samen tot één hoofdrecord.",
                        )
                    else:
                        seen_emails.add(normalized)

            if table_key == "Bedrijven":
                postcode = row.get("Postcode")
                if not _is_empty_value(postcode) and not _POSTCODE_RE.match(str(postcode).strip()):
                    add(
                        table_key, excel_row, klant_display, "Postcode", postcode,
                        "Waarschuwing", f"Ongeldige Nederlandse postcode '{postcode}'.",
                        "Corrigeer de postcode naar het formaat '1234 AB' met spatie.",
                    )
                kvk = row.get("KvK-nummer")
                if not _is_empty_value(kvk) and not _KVK_RE.match(str(kvk).strip()):
                    add(
                        table_key, excel_row, klant_display, "KvK-nummer", kvk,
                        "Waarschuwing", f"Ongeldig KvK-nummer '{kvk}'.",
                        "Corrigeer het KvK-nummer naar exact 8 cijfers (zie kvk.nl).",
                    )

            for column in date_columns:
                value = row.get(column)
                if not _is_valid_date_value(value):
                    add(
                        table_key, excel_row, klant_display, column, value,
                        "Waarschuwing",
                        f"Ongeldige of onleesbare datum '{value}' in kolom '{column}'.",
                        "Corrigeer de datum naar een geldige datum in het formaat "
                        "dd-mm-jjjj (Excel herkent dat automatisch).",
                    )

    if not rows:
        rows.append(
            {
                "Tabblad": "",
                "Rijnummer": "",
                "Klantnummer": "",
                "Kolom": "",
                "Huidige waarde": "",
                "Ernst": "OK",
                "Omschrijving fout": "Geen fouten of afwijkingen aangetroffen.",
                "Advies oplossing": "Het bestand is klaar voor import of gebruik.",
            }
        )
    return pd.DataFrame(rows, columns=list(ERROR_CONTROL_COLUMNS))


def _add_error_control_sheet(sheet, error_table):
    sheet.append(list(ERROR_CONTROL_COLUMNS))
    for row in error_table.itertuples(index=False, name=None):
        sheet.append([_excel_safe_value(value) for value in row])
    _style_header_row(sheet)
    sheet.freeze_panes = "A2"
    sheet.sheet_view.showGridLines = False

    wrap_column_indexes = {
        ERROR_CONTROL_COLUMNS.index("Omschrijving fout") + 1,
        ERROR_CONTROL_COLUMNS.index("Advies oplossing") + 1,
    }
    ernst_column = ERROR_CONTROL_COLUMNS.index("Ernst") + 1
    for row_index in range(2, sheet.max_row + 1):
        ernst = sheet.cell(row=row_index, column=ernst_column).value
        fill_color = ERROR_SEVERITY_FILLS.get(ernst)
        for column_index in range(1, len(ERROR_CONTROL_COLUMNS) + 1):
            cell = sheet.cell(row=row_index, column=column_index)
            if fill_color is not None:
                cell.fill = PatternFill(fill_type="solid", fgColor=fill_color)
            if column_index in wrap_column_indexes:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    widths = (18, 10, 14, 22, 24, 14, 50, 55)
    for column_index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(column_index)].width = width


def build_workbook(tables):
    tables = _normalize_extracted_tables(tables)
    workbook = Workbook()
    workbook.active.title = WORKSHEET_ORDER[0]
    for sheet_name in WORKSHEET_ORDER[1:]:
        workbook.create_sheet(sheet_name)

    _add_help_sheet(workbook["Uitleg"])
    _add_search_sheet(workbook["Zoeken"])
    _add_input_forms(workbook)
    for key in TABLE_SCHEMAS:
        _add_data_table(workbook[key], key, tables[key])
    _add_quick_overview(workbook["Snel overzicht"])
    _add_kpi_sheet(workbook["Cijfers"])
    _add_error_control_sheet(workbook["Foutcontrole"], build_error_control_table(tables))
    _add_list_sheet(workbook, workbook["Lijsten"])
    _add_data_validations(workbook)
    _add_conditional_formatting(workbook)
    return workbook


def _vba_assignment(table_name, form_sheet, form_row, column):
    return (
        f'    newRow.Range.Cells(1, tbl.ListColumns("{column}").Index).Value = '
        f'wsForm.Range("B{form_row}").Value\n'
    )


def _build_vba_module():
    company_assignments = "".join(
        _vba_assignment("tblBedrijven", "Voeg een nieuw bedrijf toe", row, column)
        for row, column in enumerate(TABLE_SCHEMAS["Bedrijven"]["input_columns"], start=5)
    )
    contact_assignments = "".join(
        _vba_assignment("tblContact", "Registreer contactmoment", row, column)
        for row, column in enumerate(TABLE_SCHEMAS["Contactmomenten"]["input_columns"], start=5)
    )
    company_clear = f'    wsForm.Range("B5:B{4 + len(TABLE_SCHEMAS["Bedrijven"]["input_columns"])}").ClearContents\n'
    contact_clear = f'    wsForm.Range("B5:B{4 + len(TABLE_SCHEMAS["Contactmomenten"]["input_columns"])}").ClearContents\n'
    return f'''Option Explicit

Public Sub VoegNieuwBedrijfToe()
    Dim wsForm As Worksheet, wsData As Worksheet
    Dim tbl As ListObject, newRow As ListRow
    Set wsForm = ThisWorkbook.Worksheets("Voeg een nieuw bedrijf toe")
    Set wsData = ThisWorkbook.Worksheets("Bedrijven")
    Set tbl = wsData.ListObjects("tblBedrijven")
    If Trim(CStr(wsForm.Range("B6").Value)) = "" Then
        MsgBox "Vul eerst de bedrijfsnaam in.", vbExclamation
        Exit Sub
    End If
    If tbl.ListRows.Count = 1 And tbl.DataBodyRange.Cells(1, 1).Value = "" Then
        Set newRow = tbl.ListRows(1)
    Else
        Set newRow = tbl.ListRows.Add
    End If
{company_assignments}    Application.Calculate
{company_clear}    MsgBox "Het bedrijf is toegevoegd aan Bedrijven.", vbInformation
End Sub

Public Sub RegistreerContactmoment()
    Dim wsForm As Worksheet, wsData As Worksheet
    Dim tbl As ListObject, newRow As ListRow
    Set wsForm = ThisWorkbook.Worksheets("Registreer contactmoment")
    Set wsData = ThisWorkbook.Worksheets("Contactmomenten")
    Set tbl = wsData.ListObjects("tblContact")
    If wsForm.Range("B5").Value = "" Or wsForm.Range("B6").Value = "" Then
        MsgBox "Vul minimaal Datum en Klantnummer in.", vbExclamation
        Exit Sub
    End If
    If tbl.ListRows.Count = 1 And tbl.DataBodyRange.Cells(1, 1).Value = "" Then
        Set newRow = tbl.ListRows(1)
    Else
        Set newRow = tbl.ListRows.Add
    End If
{contact_assignments}    Application.Calculate
{contact_clear}    MsgBox "Het contactmoment is toegevoegd aan Contactmomenten.", vbInformation
End Sub
'''


def preview_workbook(workbook):
    sheet_names = workbook.sheetnames
    data_sheet = workbook["Bedrijven"] if "Bedrijven" in sheet_names else None
    if data_sheet is None:
        data_sheet = next(
            (sheet for sheet in workbook.worksheets if sheet.max_row > 1 or sheet.max_column > 1),
            workbook.worksheets[0],
        )
    rows = list(data_sheet.iter_rows(max_row=min(data_sheet.max_row, 10), values_only=True))
    preview_lines = [
        "Tabbladen: " + ", ".join(sheet_names),
        "",
        f"Preview van '{data_sheet.title}' (eerste 10 rijen):",
    ]
    preview_lines.extend(
        "\t".join("" if value is None else str(value) for value in row)
        for row in rows
    )
    if not rows:
        preview_lines.append("(Geen rijen in dit tabblad.)")
    return "\n".join(preview_lines)


def _stream_generated_code(
    client,
    model,
    messages,
    provider,
    progress_callback=None,
    max_tokens=MAX_GENERATED_OUTPUT_TOKENS,
):
    request_options = {
        "model": model,
        "messages": messages,
        "temperature": 0,
        "top_p": 1,
        "max_tokens": max_tokens,
        "stream": True,
    }
    if provider == "Ollama (lokaal)":
        request_options["extra_body"] = {"options": {"num_ctx": 16384}}

    stream = client.chat.completions.create(**request_options)
    chunks = []
    recent_text = ""
    received_characters = 0
    finish_reason = None
    try:
        for chunk in stream:
            if not chunk.choices:
                continue
            choice = chunk.choices[0]
            if choice.finish_reason:
                finish_reason = choice.finish_reason
            content = choice.delta.content
            if isinstance(content, str) and content:
                chunks.append(content)
                recent_text = (recent_text + content)[-1200:]
                if (
                    len(recent_text) == 1200
                    and recent_text == recent_text[-300:] * 4
                ):
                    raise ValueError(
                        "Model raakte in een herhalingslus; gebruik kortere loops."
                    )
                received_characters += len(content)
                if progress_callback is not None:
                    progress_callback(received_characters)
    finally:
        close = getattr(stream, "close", None)
        if close is not None:
            close()
    if finish_reason == "length":
        raise GeneratedCodeTruncatedError(
            f"De AI-uitvoer is afgekapt bij de limiet van {max_tokens} uitvoertokens. "
            "Verhoog de outputlimiet van het model of vereenvoudig de Excel-instructie."
        )
    return "".join(chunks)



def _validate_custom_tables(tables):
    """Valideer de vrije tables-dictionary uit de custom_only-modus."""
    if not isinstance(tables, dict) or not tables:
        raise ValueError("extract_tables moet een niet-lege dictionary tables teruggeven.")
    if len(tables) > 50:
        raise ValueError("extract_tables mag maximaal 50 tabbladen teruggeven.")
    for key, frame in tables.items():
        if not isinstance(key, str) or not key.strip():
            raise ValueError("Elke sleutel van tables moet een niet-lege tabbladnaam zijn.")
        if not isinstance(frame, pd.DataFrame):
            raise TypeError(f"tables[{key!r}] moet een pandas.DataFrame zijn.")
        if len(frame.columns) > 200 or len(frame) > 1_000_000:
            raise ValueError(f"tables[{key!r}] is te groot voor een Excel-tabblad.")
    return tables


_INVALID_SHEET_CHARS = re.compile(r"[\\/*?:\[\]]")


def _safe_sheet_name(name, used_names):
    cleaned = _INVALID_SHEET_CHARS.sub(" ", str(name)).strip()[:31] or "Blad"
    candidate = cleaned
    suffix = 1
    while candidate in used_names:
        suffix_text = f"_{suffix}"
        candidate = cleaned[: 31 - len(suffix_text)] + suffix_text
        suffix += 1
    used_names.add(candidate)
    return candidate


def _add_dynamic_sheet(workbook, name, frame):
    sheet = workbook.create_sheet(name)
    headers = [str(column) for column in frame.columns]
    sheet.append(headers)
    for row in frame.itertuples(index=False, name=None):
        sheet.append([_excel_safe_value(value) for value in row])
    _style_header_row(sheet)
    sheet.freeze_panes = "A2"
    sheet.sheet_view.showGridLines = False
    for index, header in enumerate(headers, start=1):
        longest = len(header)
        for value in frame.iloc[:100, index - 1]:
            if pd.notna(value):
                longest = max(longest, len(str(value)))
        sheet.column_dimensions[get_column_letter(index)].width = min(max(12, longest + 2), 50)
    return sheet


def build_dynamic_workbook(tables):
    """Bouw het output-werkboek dynamisch uit de vrije tables-dictionary (custom_only)."""
    tables = _validate_custom_tables(tables)
    workbook = Workbook()
    workbook.remove(workbook.active)
    used_names = set()
    for key, frame in tables.items():
        _add_dynamic_sheet(workbook, _safe_sheet_name(key, used_names), frame)
    return workbook


def _recommended_system_message(custom_instructions):
    schema_message = "\n".join(
        f"- {key}: {', '.join(schema['input_columns'])}"
        for key, schema in TABLE_SCHEMAS.items()
    )
    system_message = (
        "Schrijf uitsluitend compacte Python-code die precies één functie "
        "`extract_tables(df)` definieert. De functie retourneert een dictionary "
        "`tables` met exact de sleutels 'Bedrijven', 'Contactpersonen', "
        "'Contactmomenten', 'Gewassen', 'Activiteiten' en 'Archief'. De DataFrames "
        "bevatten deze data-invoerkolommen in deze volgorde:\n"
        f"{schema_message}\n"
        "Schrijf geen `openpyxl`-code; vul uitsluitend de dictionary `tables` met "
        "`pandas.DataFrame`s die exact de gevraagde doelkolommen hebben. De app bouwt "
        "het volledige Excel-werkboek zelf. Importeer niets en voer geen code op "
        "topniveau uit. Gebruik alleen df, pd, np en gewone Python-basisfuncties.\n"
        "Gebruik elke doelkolom maximaal één keer; dubbele doelkolommen zijn niet toegestaan. "
        "Verwerk alle rijen van df: maak bedrijven uniek. If the source has an "
        "existing client number column, keep those values as strings; only assign "
        "new sequential numbers from 10001 for rows that have none (use the same "
        "new numbers in all related DataFrames). "
        "verwerk alfanumerieke codes veilig en gebruik `pd.to_numeric(..., errors='coerce')` "
        "voor numerieke bewerkingen. Verwijder IBAN's, BSN's, wachtwoorden en "
        "geboortedata. Splits contactpersonen en e-mailadressen naar aparte rijen/"
        "velden. Behandel persoonsnamen in 'Contactpersoon', 'Voorletters contact', "
        "'Tussenvoegsels contact' en 'Achternaam contact' als onderling te controleren "
        "bronvelden: schrijfwijzen kunnen inconsistent zijn, velden kunnen volledige "
        "namen of initialen bevatten, en een veld kan per ongeluk namen van meerdere "
        "personen combineren. Gebruik 'Contactpersoon' als vrije tekst en leid namen "
        "niet af uit de bedrijfsnaam. Normaliseer alleen duidelijke opmaakfouten zoals "
        "extra spaties en punten; verander of vul namen niet op basis van aannames en "
        "breid initialen niet uit. Houd Nederlandse tussenvoegsels bij de juiste persoon. "
        "Splits een slash-, ampersand- of 'en'-lijst alleen in aparte contactpersonen "
        "als de namen betrouwbaar aan elkaar te koppelen zijn; voeg anders geen namen "
        "samen of verzin geen koppeling en bewaar de oorspronkelijke tekst bij "
        "'Opmerkingen'. Waarden zoals 'de directie', 'Afdeling verkoop' of 't.a.v.' "
        "zijn geen persoonsnamen; verzin daarvoor geen contactpersoon. "
        "Derive the year of an activity from the event group header text "
        "(e.g. 'Factuur 2014', 'Spuitlicentie 2020') when present, otherwise from "
        "any date value in that column group. Pre-2022 goes to Archief, 2022 and "
        "later to Activiteiten. If neither a year nor a date exists, put it in "
        "Activiteiten with an empty Startdatum. Read column names exactly as given "
        "in the JSON; they are pre-normalized combinations of header row 1 and row 2. "
        "Lees bronkolommen veilig met `df.get`; gebruik voor "
        "selecties van meerdere kolommen altijd `reindex(columns=...)` zodat "
        "ontbrekende bronkolommen als lege kolommen worden behandeld, niet als fout. "
        "Let bij het toewijzen van DataFrame-kolomnamen strikt op het aantal kolommen: "
        "voer nooit `frame.columns = kolommenlijst` uit tenzij beide lengtes exact gelijk "
        "zijn. Maak DataFrames bij voorkeur met een dictionary van benoemde kolommen. "
        "Als een doelkolom ontbreekt, laat die weg; de app vult ontbrekende doelkolommen "
        "veilig aan. Gebruik geen DataFrame met minder waarden en wijs daar achteraf een "
        "langere lijst kolomnamen aan toe. "
        "nieuwe velden waar nodig de expliciete standaardwaarden Status='Actief' en "
        "Land='Nederland'. Vul overige ontbrekende gegevens met lege waarden en verzin "
        "geen brondata. Retourneer `tables` vanuit de functie. Geen markdown, comments "
        "of uitleg."
    )
    if custom_instructions and custom_instructions.strip():
        system_message += (
            "\n\nAanvullende gebruikersinstructies (houd je nog steeds strikt aan "
            "het vaste 6-tabbladen schema en de validatieregels):\n"
            f"{custom_instructions.strip()}"
        )
    return system_message


def _custom_only_system_message(custom_instructions):
    return (
        "Schrijf uitsluitend compacte Python-code die precies één functie "
        "`extract_tables(df)` definieert. De functie retourneert een dictionary "
        "`tables` van het type dict[str, pandas.DataFrame]. Jij bepaalt volledig "
        "zelf welke tabbladnamen (sleutels) en kolommen de DataFrames krijgen; "
        "volg daarbij strikt de gebruikersinstructie hieronder en de structuur "
        "van het bronbestand.\n"
        "Lees het bron-DataFrame `df` met gewone pandas/Python: gebruik `df.get` "
        "voor bronkolommen en `reindex(columns=...)` voor selecties van meerdere "
        "kolommen, zodat ontbrekende kolommen als lege kolommen worden behandeld. "
        "Maak DataFrames bij voorkeur met een dictionary van benoemde kolommen en "
        "let op dat het aantal kolomnamen exact overeenkomt met het aantal waarden. "
        "Verwijder IBAN's, BSN's, wachtwoorden en geboortedata. Vul ontbrekende "
        "gegevens met lege waarden en verzin geen brondata.\n"
        "Schrijf geen `openpyxl`-code; de app bouwt het Excel-werkboek zelf op uit "
        "`tables`. Importeer niets en voer geen code op topniveau uit. Gebruik "
        "alleen df, pd, np en gewone Python-basisfuncties. Retourneer `tables` "
        "vanuit de functie. Geen markdown, comments of uitleg.\n\n"
        "Gebruikersinstructie (bepaalt volledig de tabbladen en kolommen):\n"
        f"{custom_instructions.strip()}"
    )

def request_transform(
    frame,
    instruction,
    api_key,
    base_url,
    model,
    provider="OpenAI",
    context_rows=3,
    progress_callback=None,
    custom_instructions: str | None = None,
    prompt_mode: str = "recommended",
):
    validate_api_base_url(base_url, provider)
    context_rows = parse_context_rows(context_rows)
    if not api_key.strip() and provider != "Ollama (lokaal)":
        raise ValueError("Vul een API-key in of configureer deze in .env.")
    if not model.strip():
        raise ValueError("Vul een modelnaam of Azure-deploymentnaam in.")

    client = OpenAI(
        api_key=api_key.strip() or "ollama",
        base_url=base_url.strip().rstrip("/"),
        timeout=600.0,
    )
    if prompt_mode not in ("recommended", "custom_only"):
        prompt_mode = "recommended"
    if prompt_mode == "custom_only" and not (custom_instructions or "").strip():
        raise ValueError(
            "Vul een eigen prompt in wanneer je kiest voor 'Volledig eigen prompt'."
        )
    user_message = (
        "Verwerk het bestand volgens de systeeminstructies. "
        f"Kolomnamen en maximaal de eerste {context_rows} voorbeeldrijen met "
        "niet-lege waarden (JSON):\n"
        f"{build_api_sample(frame, context_rows)}"
    )
    if prompt_mode == "custom_only":
        system_message = _custom_only_system_message(custom_instructions)
    else:
        system_message = _recommended_system_message(custom_instructions)
    messages = [
        {"role": "system", "content": system_message},
        {"role": "user", "content": user_message},
    ]
    best_code = None
    best_tables = None
    last_error = None
    for _ in range(MAX_EXTRACTION_ATTEMPTS):
        content = _stream_generated_code(
            client,
            model.strip(),
            messages,
            provider,
            progress_callback,
        )
        if not content:
            raise ValueError("De AI-provider heeft een leeg antwoord teruggegeven.")
        code = extract_python_code(content)
        try:
            tables = execute_extraction_code(frame, code, normalize=prompt_mode != "custom_only")
        except ValueError as exc:
            last_error = exc
            retry_guidance = (
                "Fix ONLY the reported problem. Same constraints: one "
                "function extract_tables(df), no imports, no module-level "
                "code, no try/except is still banned (unless you changed "
                "that in step 3), return the same dictionary of six DataFrames."
            )
            if "Length mismatch" in str(exc) and ".columns" in code:
                retry_guidance += (
                    " The DataFrame.columns assignment has a length mismatch. "
                    "Do not pad or truncate data and do not assign a longer "
                    "columns list. Build the DataFrame with a dictionary whose "
                    "keys are the actual target column names, or keep the "
                    "existing meaningful column names and omit missing target "
                    "columns so the app can fill them. Ensure each row value "
                    "matches its named field; then verify the number of fields."
                )
            messages.extend(
                [
                    {"role": "assistant", "content": code},
                    {
                        "role": "user",
                        "content": f"{exc}\n\n{retry_guidance}",
                    },
                ]
            )
            continue
        best_code = code
        best_tables = tables
        break

    if best_tables is None:
        remediation = ""
        if (
            last_error is not None
            and "Length mismatch" in str(last_error)
            and ".columns" in str(last_error)
        ):
            remediation = (
                " Controleer dat elke DataFrame evenveel kolommen heeft als de "
                "toegewezen kolomnamen. Gebruik benoemde kolommen en laat "
                "ontbrekende doelkolommen weg; de app vult die zelf aan."
            )
        raise ValueError(
            f"De AI-code bleef ongeldig na {MAX_EXTRACTION_ATTEMPTS} pogingen: "
            f"{last_error}.{remediation}"
        ) from last_error
    if prompt_mode == "custom_only":
        return build_dynamic_workbook(best_tables), best_code
    return build_workbook(best_tables), best_code


def request_vba_module(
    api_key,
    base_url,
    model,
    provider="OpenAI",
    custom_instructions: str | None = None,
):
    validate_api_base_url(base_url, provider)
    if not api_key.strip() and provider != "Ollama (lokaal)":
        raise ValueError("Vul een API-key in of configureer deze in .env.")
    if not model.strip():
        raise ValueError("Vul een modelnaam of Azure-deploymentnaam in.")

    client = OpenAI(
        api_key=api_key.strip() or "ollama",
        base_url=base_url.strip().rstrip("/"),
        timeout=600.0,
    )
    company_columns = ", ".join(TABLE_SCHEMAS["Bedrijven"]["input_columns"])
    contact_columns = ", ".join(
        TABLE_SCHEMAS["Contactmomenten"]["input_columns"]
    )
    system_message = (
        "Produce one standard VBA module as plain VBA source only. Define exactly "
        "two public macros: VoegNieuwBedrijfToe and RegistreerContactmoment. "
        "This code is for human review and later manual import; it will never be "
        "executed by the web server. The first macro reads the form sheet "
        "'Voeg een nieuw bedrijf toe', cells B5 onward, and adds a row to the "
        "Excel table 'tblBedrijven' on sheet 'Bedrijven'. The company name is "
        "required in B6. Map these fields in this exact order: "
        f"{company_columns}. After adding a row, recalculate and clear the used "
        "form cells. The second macro reads the form sheet 'Registreer "
        "contactmoment', cells B5 onward, and adds a row to table 'tblContact' "
        "on sheet 'Contactmomenten'. Date in B5 and client number in B6 are "
        "required. Map these fields in this exact order: "
        f"{contact_columns}. After adding a row, recalculate and clear the used "
        "form cells. Handle a blank placeholder table row safely. Use only "
        "ordinary worksheet, ListObject, and MsgBox operations. Include "
        "Option Explicit. Do not define event handlers, auto-run procedures, "
        "extra public routines, or module-level executable code. Do not use "
        "file, network, shell, process, registry, API, or dynamic-code features. "
        "Use ASCII characters only. Do not include an Attribute VB_Name line, "
        "markdown fences, comments, or explanations."
    )
    if custom_instructions and custom_instructions.strip():
        system_message += (
            "\n\nAdditional user instructions (still strictly follow every rule "
            "above, including the fixed two-macro structure and validation rules):\n"
            f"{custom_instructions.strip()}"
        )
    content = _stream_generated_code(
        client,
        model.strip(),
        [
            {"role": "system", "content": system_message},
            {
                "role": "user",
                "content": (
                    "Generate the two macros for the fixed workbook schema "
                    "described in the system message. Do not request or infer "
                    "any workbook data."
                ),
            },
        ],
        provider,
        max_tokens=MAX_GENERATED_OUTPUT_TOKENS,
    )
    if not content:
        raise ValueError("De AI-provider heeft geen VBA-code teruggegeven.")
    code = validate_vba_module(extract_vba_code(content))
    return (
        'Attribute VB_Name = "ExcelSorterenAutomatisering"\r\n'
        + code.replace("\r\n", "\n").replace("\n", "\r\n")
        + "\r\n"
    )


def _clean_source_value(value):
    if isinstance(value, str):
        return " ".join(value.replace("\xa0", " ").split())
    return value


def load_source_dataframe(source_path):
    workbook = load_workbook(source_path, data_only=True)
    worksheet = workbook.active
    first_row_values = [
        _clean_source_value(worksheet.cell(row=1, column=column).value)
        for column in range(1, worksheet.max_column + 1)
    ]
    second_row_values = [
        _clean_source_value(worksheet.cell(row=2, column=column).value)
        for column in range(1, worksheet.max_column + 1)
    ]
    first_row_count = sum(value is not None and value != "" for value in first_row_values)
    second_row_count = sum(value is not None and value != "" for value in second_row_values)

    # A single title or sheet label in row 1 is not a header group. This keeps
    # normal two-level tables and the common "title row + header row" layout distinct.
    first_row_is_title_only = (
        first_row_count <= 1
        and second_row_count > first_row_count
    )
    first_row_empty = first_row_count == 0
    if first_row_empty or first_row_is_title_only:
        header_rows = [2]
    elif second_row_count == 0:
        header_rows = [1]
    else:
        header_rows = [1, 2]
    data_start_row = header_rows[-1] + 1
    header_row = header_rows[0]
    second_header_row = header_rows[1] if len(header_rows) > 1 else None
    for merged_range in list(worksheet.merged_cells.ranges):
        if merged_range.min_row <= 1 <= merged_range.max_row:
            header = worksheet.cell(row=1, column=merged_range.min_col).value
            worksheet.unmerge_cells(str(merged_range))
            for column in range(merged_range.min_col, merged_range.max_col + 1):
                worksheet.cell(row=1, column=column).value = header

    headers = []
    source_columns = []
    used_headers = set()
    duplicate_counts = {}
    for column in range(1, worksheet.max_column + 1):
        first_header = _clean_source_value(
            worksheet.cell(row=header_row, column=column).value
        )
        second_header = (
            _clean_source_value(
                worksheet.cell(row=second_header_row, column=column).value
            )
            if second_header_row is not None
            else None
        )
        first_header = "" if first_header is None else str(first_header)
        second_header = "" if second_header is None else str(second_header)
        if first_header and second_header:
            header = f"{first_header} - {second_header}"
        else:
            header = first_header or second_header
        if not header:
            continue

        base_header = header
        suffix = duplicate_counts.get(base_header, 1)
        while header in used_headers:
            suffix += 1
            header = f"{base_header}_{suffix}"
        duplicate_counts[base_header] = suffix
        used_headers.add(header)
        headers.append(header)
        source_columns.append(column)

    rows = [
        [
            _clean_source_value(worksheet.cell(row=row, column=column).value)
            for column in source_columns
        ]
        for row in range(data_start_row, worksheet.max_row + 1)
    ]
    workbook.close()
    return pd.DataFrame(rows, columns=headers)
