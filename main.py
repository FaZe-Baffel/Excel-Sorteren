import ast
import datetime
import ipaddress
import json
import math
import os
import re
import sys
import threading
from pathlib import Path
from urllib.parse import urlsplit

import customtkinter as ctk
import pandas as pd
from dotenv import load_dotenv
from openai import OpenAI
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from tkinter import filedialog, messagebox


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

SAFE_DATAFRAME_METHODS = {
    "abs",
    "apply",
    "applymap",
    "assign",
    "copy",
    "astype",
    "clip",
    "drop",
    "drop_duplicates",
    "dropna",
    "duplicated",
    "fillna",
    "filter",
    "mask",
    "map",
    "reindex",
    "rename",
    "replace",
    "reset_index",
    "round",
    "set_index",
    "sort_index",
    "sort_values",
    "itertuples",
    "iterrows",
    "where",
}
SAFE_STRING_METHODS = {
    "items",
    "format",
    "format_map",
    "capitalize",
    "casefold",
    "contains",
    "count",
    "endswith",
    "extract",
    "extractall",
    "find",
    "get",
    "isalnum",
    "isalpha",
    "isdigit",
    "islower",
    "isspace",
    "istitle",
    "isupper",
    "join",
    "len",
    "lower",
    "lstrip",
    "match",
    "normalize",
    "pad",
    "removeprefix",
    "removesuffix",
    "repeat",
    "replace",
    "rsplit",
    "rstrip",
    "slice",
    "slice_replace",
    "split",
    "startswith",
    "strip",
    "title",
    "upper",
    "wrap",
}
SAFE_COLLECTION_METHODS = {
    "extend",
    "index",
    "keys",
    "pop",
    "update",
    "values",
}
SAFE_DATETIME_METHODS = {
    "ceil",
    "day_name",
    "floor",
    "fromisoformat",
    "fromtimestamp",
    "isocalendar",
    "isoweekday",
    "month_name",
    "normalize",
    "round",
    "strftime",
    "strptime",
    "timestamp",
    "today",
    "utcnow",
    "weekday",
    "now",
    "isoformat",
    "date",
    "time",
    "replace",
    "astimezone",
    "utcoffset",
    "tzname",
    "dst",
    "toordinal",
    "timetuple",
    "to_period",
    "tz_convert",
    "tz_localize",
}
SAFE_PANDAS_FUNCTIONS = {
    "concat",
    "isna",
    "notna",
    "to_datetime",
    "to_numeric",
    "to_timedelta",
}
SAFE_MODULE_ATTRIBUTES = {
    "re": {
        "A",
        "ASCII",
        "DEBUG",
        "DOTALL",
        "I",
        "IGNORECASE",
        "L",
        "LOCALE",
        "M",
        "MULTILINE",
        "S",
        "U",
        "UNICODE",
        "VERBOSE",
        "X",
        "compile",
        "escape",
        "findall",
        "finditer",
        "fullmatch",
        "match",
        "search",
        "split",
        "sub",
        "subn",
    },
    "datetime": {
        "MAXYEAR",
        "MINYEAR",
        "date",
        "datetime",
        "time",
        "timedelta",
        "timezone",
    },
    "math": {
        "ceil",
        "e",
        "fabs",
        "floor",
        "inf",
        "isfinite",
        "isinf",
        "isnan",
        "nan",
        "pi",
        "sqrt",
        "trunc",
    },
}
SAFE_MODULE_FUNCTIONS = {
    "re": {
        "compile",
        "escape",
        "findall",
        "finditer",
        "fullmatch",
        "match",
        "search",
        "split",
        "sub",
        "subn",
    },
    "datetime": {"date", "datetime", "time", "timedelta", "timezone"},
    "math": {
        "ceil",
        "fabs",
        "floor",
        "isfinite",
        "isinf",
        "isnan",
        "sqrt",
        "trunc",
    },
}
SAFE_OPENPYXL_METHODS = {
    "add",
    "add_data_validation",
    "add_table",
    "append",
    "calculate_dimension",
    "cell",
    "create_sheet",
    "iter_cols",
    "iter_rows",
    "merge_cells",
    "remove",
    "unmerge_cells",
}
SAFE_OPENPYXL_ATTRIBUTES = {
    "active",
    "allow_blank",
    "alignment",
    "auto_filter",
    "border",
    "column",
    "column_dimensions",
    "comment",
    "conditional_formatting",
    "coordinate",
    "data_type",
    "dimensions",
    "error",
    "errorTitle",
    "fill",
    "font",
    "formula1",
    "formula2",
    "freeze_panes",
    "has_style",
    "height",
    "hyperlink",
    "max_column",
    "max_row",
    "min_column",
    "min_row",
    "number_format",
    "protection",
    "prompt",
    "promptTitle",
    "row",
    "row_dimensions",
    "sheetnames",
    "showDropDown",
    "showErrorMessage",
    "showInputMessage",
    "style",
    "tableStyleInfo",
    "title",
    "type",
    "value",
    "width",
    "worksheets",
}
SAFE_ATTRIBUTES = (
    SAFE_DATAFRAME_METHODS
    | SAFE_STRING_METHODS
    | SAFE_DATETIME_METHODS
    | SAFE_COLLECTION_METHODS
    | SAFE_PANDAS_FUNCTIONS
    | SAFE_OPENPYXL_METHODS
    | SAFE_OPENPYXL_ATTRIBUTES
    | {
        "columns",
        "date",
        "day",
        "dayofweek",
        "dtypes",
        "dt",
        *SAFE_MODULE_ATTRIBUTES["re"],
        *SAFE_MODULE_ATTRIBUTES["datetime"],
        *SAFE_MODULE_ATTRIBUTES["math"],
        "hour",
        "index",
        "iloc",
        "loc",
        "minute",
        "month",
        "NA",
        "NaT",
        "quarter",
        "second",
        "shape",
        "str",
        "week",
        "weekday",
        "year",
        "empty",
        "itertuples",
        "iterrows",
        "tolist",
        "values",
    }
)
SAFE_FACTORY_NAMES = {
    "Alignment",
    "Border",
    "CellIsRule",
    "DataValidation",
    "Font",
    "FormulaRule",
    "PatternFill",
    "Side",
    "Table",
    "TableStyleInfo",
    "Workbook",
    "dataframe_to_rows",
    "get_column_letter",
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
RESERVED_NAMES = (
    {"df", "pd", "wb"} | SAFE_FACTORY_NAMES | SAFE_BUILTIN_NAMES | SAFE_MODULE_NAMES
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
}
ALLOWED_AST_NODES = (
    ast.Module,
    ast.Assign,
    ast.AugAssign,
    ast.Assert,
    ast.Delete,
    ast.Expr,
    ast.ExceptHandler,
    ast.FunctionDef,
    ast.arguments,
    ast.arg,
    ast.Return,
    ast.Lambda,
    ast.For,
    ast.If,
    ast.Raise,
    ast.Try,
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
    ast.Import,
    ast.ImportFrom,
    ast.Global,
    ast.Nonlocal,
    ast.AsyncFunctionDef,
    ast.Await,
)


MAX_GENERATED_LOOP_ITERATIONS = 100_000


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
    """Serialize columns once and only non-empty values in selected leading rows."""
    context_rows = parse_context_rows(context_rows)
    columns = [str(column) for column in frame.columns]
    compact_rows = [
        {
            column: value
            for column, value in zip(columns, row)
            if pd.notna(value)
        }
        for row in frame.head(context_rows).itertuples(index=False, name=None)
    ]
    return json.dumps(
        {
            "columns": columns,
            "first_rows_non_empty": compact_rows,
        },
        ensure_ascii=False,
        default=str,
    )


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

    safe_roots = {"datetime", "math", "openpyxl", "pandas", "re"}

    def is_safe_import(node):
        if isinstance(node, ast.Import):
            return all(alias.name.split(".", 1)[0] in safe_roots for alias in node.names)
        if isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            return node.module.split(".", 1)[0] in safe_roots
        return False

    safe_imports = [node for node in tree.body if is_safe_import(node)]
    if not safe_imports:
        return code

    remaining_nodes = [node for node in tree.body if node not in safe_imports]
    has_shared_lines = any(
        first.lineno <= second.end_lineno and second.lineno <= first.end_lineno
        for index, first in enumerate(tree.body)
        for second in tree.body[index + 1 :]
    )
    if has_shared_lines:
        tree.body = remaining_nodes
        return ast.unparse(tree)

    lines = code.splitlines(keepends=True)
    for node in reversed(safe_imports):
        del lines[node.lineno - 1 : node.end_lineno]
    return "".join(lines)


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
            raise ValueError("Privé- en dunder-attributen zijn niet toegestaan.")
        if isinstance(node, ast.Name) and node.id not in allowed_names:
            raise ValueError(f"Niet-toegestane naam in code: {node.id}.")
        if (
            isinstance(node, ast.Attribute)
            and node.attr not in SAFE_ATTRIBUTES
            and node.attr[0:1] != "_"
        ):
            raise ValueError(f"Niet-toegestaan attribuut: {node.attr}.")
        if isinstance(node, ast.Call):
            function = node.func
            if isinstance(function, ast.Name):
                allowed = function.id in (
                    SAFE_FACTORY_NAMES | SAFE_BUILTIN_NAMES | function_names
                )
            elif isinstance(function, ast.Lambda):
                allowed = True
            elif isinstance(function, ast.Attribute):
                if function.attr in BLOCKED_METHOD_NAMES:
                    allowed = False
                elif function.attr in {"format", "format_map"}:
                    template = function.value
                    allowed = (
                        isinstance(template, ast.Constant)
                        and isinstance(template.value, str)
                        and "__" not in template.value
                    )
                elif (
                    isinstance(function.value, ast.Name)
                    and function.value.id in SAFE_MODULE_FUNCTIONS
                ):
                    allowed = function.attr in SAFE_MODULE_FUNCTIONS[function.value.id]
                elif isinstance(function.value, ast.Name) and function.value.id == "pd":
                    allowed = function.attr in SAFE_PANDAS_FUNCTIONS
                else:
                    allowed = function.attr in (
                        SAFE_DATAFRAME_METHODS
                        | SAFE_STRING_METHODS
                        | SAFE_DATETIME_METHODS
                        | SAFE_COLLECTION_METHODS
                        | SAFE_OPENPYXL_METHODS
                    ) or function.attr[0:1] == "_"
            else:
                allowed = False
            if not allowed:
                name = getattr(function, "id", getattr(function, "attr", type(function).__name__))
                raise ValueError(f"Niet-toegestane functie of methode: {name}.")

    if not tree.body:
        raise ValueError("De AI-code is leeg.")
    return code


def build_workbook(frame, code):
    code = strip_safe_imports(code)
    code = validate_transform_code(code)
    workbook = Workbook()
    workbook.remove(workbook.active)
    safe_builtins = {
        "len": len,
        "range": _bounded_range,
        "enumerate": enumerate,
        "zip": zip,
        "str": str,
        "int": int,
        "float": float,
        "bool": bool,
        "list": list,
        "dict": dict,
        "set": set,
        "tuple": tuple,
        "min": min,
        "max": max,
        "sum": sum,
        "round": round,
        "abs": abs,
        "isinstance": isinstance,
        "sorted": sorted,
        "reversed": reversed,
        "any": any,
        "all": all,
        "print": print,
        "Exception": Exception,
        "ValueError": ValueError,
        "TypeError": TypeError,
        "KeyError": KeyError,
        "IndexError": IndexError,
        "AttributeError": AttributeError,
        "ZeroDivisionError": ZeroDivisionError,
    }
    namespace = {
        "Alignment": Alignment,
        "Border": Border,
        "CellIsRule": CellIsRule,
        "DataValidation": DataValidation,
        "datetime": datetime,
        "Font": Font,
        "FormulaRule": FormulaRule,
        "math": math,
        "PatternFill": PatternFill,
        "re": re,
        "Side": Side,
        "Table": Table,
        "TableStyleInfo": TableStyleInfo,
        "Workbook": Workbook,
        "all": all,
        "any": any,
        "abs": abs,
        "dataframe_to_rows": dataframe_to_rows,
        "df": frame.copy(),
        "bool": bool,
        "dict": dict,
        "enumerate": enumerate,
        "float": float,
        "get_column_letter": get_column_letter,
        "int": int,
        "isinstance": isinstance,
        "len": len,
        "list": list,
        "max": max,
        "min": min,
        "pd": pd,
        "print": print,
        "range": _bounded_range,
        "reversed": reversed,
        "round": round,
        "set": set,
        "sorted": sorted,
        "str": str,
        "sum": sum,
        "tuple": tuple,
        "wb": workbook,
        "zip": zip,
        "__builtins__": safe_builtins,
    }
    tree = ast.parse(code, mode="exec")
    top_level_functions = [
        node for node in tree.body if isinstance(node, ast.FunctionDef)
    ]
    existing_names = {
        node.id for node in ast.walk(tree) if isinstance(node, ast.Name)
    }
    tree = _BoundWhileLoops(existing_names).visit(tree)
    ast.fix_missing_locations(tree)
    exec(compile(tree, "<AI openpyxl-workbook>", "exec"), namespace, namespace)
    result_wb = namespace.get("wb")
    if not isinstance(result_wb, Workbook):
        raise ValueError("De gegenereerde code heeft wb niet als Excel-werkboek behouden.")

    def has_generated_sheets(candidate):
        return bool(candidate.sheetnames) and not (
            candidate.sheetnames == ["Sheet"]
            and candidate.active.max_row == 1
            and candidate.active.max_column == 1
            and candidate.active["A1"].value is None
        )

    if not has_generated_sheets(result_wb):
        supported_functions = []
        for function_node in top_level_functions:
            args = function_node.args
            positional_args = args.posonlyargs + args.args
            if (
                len(positional_args) <= 2
                and args.vararg is None
                and args.kwarg is None
                and not args.kwonlyargs
            ):
                supported_functions.append(function_node)

        preferred_names = {
            "main",
            "build_workbook",
            "create_workbook",
            "generate_workbook",
            "make_workbook",
            "maak_werkboek",
            "bouw_werkboek",
            "maak_excel",
            "genereer_werkboek",
        }
        preferred_functions = [
            node for node in supported_functions if node.name.lower() in preferred_names
        ]
        if len(preferred_functions) == 1:
            entrypoint = preferred_functions[0]
        elif len(supported_functions) == 1:
            entrypoint = supported_functions[0]
        else:
            entrypoint = None
            if len(supported_functions) > 1:
                raise ValueError(
                    "Er zijn meerdere mogelijke hoofdfuncties, maar geen eenduidige "
                    "entrypoint; roep de bedoelde functie expliciet aan."
                )

        if entrypoint is not None:
            function = namespace.get(entrypoint.name)
            if callable(function):
                positional_args = entrypoint.args.posonlyargs + entrypoint.args.args
                if len(positional_args) == 1:
                    result = function(namespace["df"])
                elif len(positional_args) == 2:
                    result = function(namespace["df"], result_wb)
                else:
                    result = function()
                if isinstance(result, Workbook):
                    result_wb = result

    if not has_generated_sheets(result_wb):
        raise ValueError("De gegenereerde code heeft geen werkbladen aan het Excel-bestand toegevoegd.")
    if "Sheet" in result_wb.sheetnames and len(result_wb.sheetnames) > 1:
        default_sheet = result_wb["Sheet"]
        if (
            default_sheet.max_row == 1
            and default_sheet.max_column == 1
            and default_sheet["A1"].value is None
        ):
            result_wb.remove(default_sheet)
    return result_wb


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


def _stream_generated_code(client, model, messages, provider, progress_callback=None):
    request_options = {
        "model": model,
        "messages": messages,
        "temperature": 0,
        "stream": True,
    }
    if provider == "Ollama (lokaal)":
        request_options["max_tokens"] = 16384
        request_options["extra_body"] = {"options": {"num_ctx": 16384}}
    else:
        request_options["max_tokens"] = 65536

    stream = client.chat.completions.create(**request_options)
    chunks = []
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
                received_characters += len(content)
                if progress_callback is not None:
                    progress_callback(received_characters)
    finally:
        close = getattr(stream, "close", None)
        if close is not None:
            close()
    if finish_reason == "length":
        raise GeneratedCodeTruncatedError(
            "De AI-uitvoer is afgekapt omdat de maximale outputlengte is bereikt. "
            "Verhoog de outputlimiet van het model of vereenvoudig de Excel-instructie."
        )
    return "".join(chunks)


def request_transform(
    frame,
    instruction,
    api_key,
    base_url,
    model,
    provider="OpenAI",
    context_rows=3,
    progress_callback=None,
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
    system_message = (
        "Genereer uitsluitend volledige uitvoerbare Python-code voor een Excel-werkboek "
        "met het bestaande df en lege wb. Maak alle gevraagde tabbladen en verwerk het "
        "volledige df. Gebruik compacte loops en hulpfuncties voor herhalende tabbladen "
        "en kolommen in plaats van code te herhalen; maak minstens één werkblad. "
        "Voeg alle tabbladen rechtstreeks toe aan het bestaande object wb (maak geen "
        "nieuw Workbook() aan) en laat geen onuitgevoerde functies staan: roep de "
        "hoofdfunctie onderaan het script aan. "
        "Gebruik voor stringinterpolatie bij voorkeur f-strings, zoals f'A{row}'. "
        "Top-level imports van pandas, openpyxl, re, datetime en math worden verwijderd; "
        "andere imports zijn verboden. Beschikbaar: pd, wb, re, datetime, math, "
        "Alignment, Border, Side, Table, TableStyleInfo, DataValidation, PatternFill, "
        "Font, FormulaRule, CellIsRule, get_column_letter, dataframe_to_rows en veilige "
        "basisfuncties. Gebruik waar nuttig tabellen, formules, validatie en opmaak. "
        "Geen bestandstoegang, netwerk, subprocessen, eval, exec of wb.save(); de app "
        "slaat wb zelf op. Geen markdown of uitleg."
    )
    user_message = (
        f"Gebruikersinstructie:\n{instruction.strip()}\n\n"
        f"Kolomnamen en maximaal de eerste {context_rows} voorbeeldrijen met niet-lege waarden (JSON):\n"
        f"{build_api_sample(frame, context_rows)}"
    )
    messages = [
        {"role": "system", "content": system_message},
        {"role": "user", "content": user_message},
    ]
    content = _stream_generated_code(
        client,
        model.strip(),
        messages,
        provider,
        lambda count: progress_callback("generating", count) if progress_callback else None,
    )
    if not content:
        raise ValueError("De AI-provider heeft een leeg antwoord teruggegeven.")
    code = extract_python_code(content)
    try:
        workbook = build_workbook(frame, code)
    except Exception as code_error:
        repair_messages = [
            {"role": "system", "content": system_message},
            {"role": "user", "content": user_message},
            {"role": "assistant", "content": content},
            {
                "role": "user",
                "content": (
                    "Je vorige code kon niet worden gevalideerd of uitgevoerd. Corrigeer "
                    "de code op basis van deze foutmelding en geef uitsluitend de volledige, "
                    "uitvoerbare Python-code terug, zonder markdown of uitleg. "
                    "Foutmelding: "
                    f"{type(code_error).__name__}: {code_error}"
                ),
            },
        ]
        repaired_content = _stream_generated_code(
            client,
            model.strip(),
            repair_messages,
            provider,
            lambda count: progress_callback("repairing", count) if progress_callback else None,
        )
        if not repaired_content:
            raise ValueError(f"{code_error} De herstelpoging gaf geen code terug.") from code_error
        code = extract_python_code(repaired_content)
        try:
            workbook = build_workbook(frame, code)
        except Exception as repair_error:
            raise ValueError(
                f"De AI-code bleef ongeldig na één herstelpoging: "
                f"{type(repair_error).__name__}: {repair_error}"
            ) from repair_error
    return workbook, code


class ExcelSorterenApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Excel Sorteren - AI-assistent")
        self.geometry("900x800")
        self.minsize(720, 600)

        ctk.set_appearance_mode(os.getenv("APPEARANCE_MODE", "System"))
        ctk.set_default_color_theme("blue")

        self.file_path = None
        self.result_workbook = None
        self.generated_code = None
        self.busy = False

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(6, weight=1)

        ctk.CTkLabel(
            self,
            text="Excel Sorteren",
            font=ctk.CTkFont(size=26, weight="bold"),
        ).grid(row=0, column=0, padx=24, pady=(20, 2), sticky="w")
        ctk.CTkLabel(
            self,
            text="Bouw complete Excel-werkboeken lokaal op met AI-gegenereerde pandas- en openpyxl-code.",
            text_color=("gray35", "gray70"),
        ).grid(row=1, column=0, padx=24, pady=(0, 14), sticky="w")

        self.file_frame = ctk.CTkFrame(self)
        self.file_frame.grid(row=2, column=0, padx=24, pady=8, sticky="ew")
        self.file_frame.grid_columnconfigure(1, weight=1)
        self.file_button = ctk.CTkButton(self.file_frame, text="Kies Excel-bestand", command=self.choose_file)
        self.file_button.grid(row=0, column=0, padx=12, pady=12)
        self.file_label = ctk.CTkLabel(self.file_frame, text="Geen bestand geselecteerd", anchor="w")
        self.file_label.grid(row=0, column=1, padx=8, pady=12, sticky="ew")

        self.config_frame = ctk.CTkFrame(self)
        self.config_frame.grid(row=3, column=0, padx=24, pady=8, sticky="ew")
        self.config_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.config_frame, text="Provider").grid(
            row=0, column=0, padx=12, pady=(12, 6), sticky="w"
        )
        self.provider_menu = ctk.CTkOptionMenu(
            self.config_frame,
            values=list(PROVIDERS),
            command=self.provider_changed,
        )
        self.provider_menu.grid(row=0, column=1, padx=12, pady=(12, 6), sticky="ew")
        self.provider_menu.set("OpenAI")

        ctk.CTkLabel(self.config_frame, text="API-key").grid(
            row=1, column=0, padx=12, pady=6, sticky="w"
        )
        self.api_key_entry = ctk.CTkEntry(self.config_frame, show="*")
        self.api_key_entry.grid(row=1, column=1, padx=12, pady=6, sticky="ew")
        self.api_key_entry.insert(0, os.getenv(PROVIDERS["OpenAI"]["key"], ""))

        ctk.CTkLabel(self.config_frame, text="Base-URL").grid(
            row=2, column=0, padx=12, pady=6, sticky="w"
        )
        self.base_url_entry = ctk.CTkEntry(self.config_frame)
        self.base_url_entry.grid(row=2, column=1, padx=12, pady=6, sticky="ew")

        ctk.CTkLabel(self.config_frame, text="Model / deployment").grid(
            row=3, column=0, padx=12, pady=(6, 12), sticky="w"
        )
        self.model_entry = ctk.CTkEntry(self.config_frame)
        self.model_entry.grid(row=3, column=1, padx=12, pady=(6, 12), sticky="ew")
        self.provider_changed("OpenAI")

        ctk.CTkLabel(self.config_frame, text="Voorbeeldrijen als context (0-1000)").grid(
            row=4, column=0, padx=12, pady=(6, 12), sticky="w"
        )
        self.context_rows_entry = ctk.CTkEntry(self.config_frame, width=100)
        self.context_rows_entry.grid(row=4, column=1, padx=12, pady=(6, 12), sticky="w")
        self.context_rows_entry.insert(0, os.getenv("CONTEXT_ROWS", "3"))

        ctk.CTkLabel(self, text="Wat wil je met het Excel-bestand doen?").grid(
            row=5, column=0, padx=24, pady=(12, 4), sticky="w"
        )
        self.instruction_box = ctk.CTkTextbox(self, height=85)
        self.instruction_box.grid(row=6, column=0, padx=24, pady=(0, 12), sticky="nsew")
        self.instruction_box.insert(
            "1.0",
            "Verwijder lege rijen, splits Voor- en Achternaam en sorteer op Datum.",
        )

        self.action_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.action_frame.grid(row=7, column=0, padx=24, pady=4, sticky="ew")
        self.action_frame.grid_columnconfigure(0, weight=1)
        self.process_button = ctk.CTkButton(
            self.action_frame,
            text="Verwerk Excel",
            command=self.process_file,
            height=38,
        )
        self.process_button.grid(row=0, column=0, padx=(0, 8), sticky="ew")
        self.code_button = ctk.CTkButton(
            self.action_frame,
            text="Bekijk gegenereerde code",
            command=self.show_code,
            state="disabled",
            fg_color="gray",
        )
        self.code_button.grid(row=0, column=1, padx=8)
        self.save_button = ctk.CTkButton(
            self.action_frame,
            text="Opslaan als...",
            command=self.save_result,
            state="disabled",
            fg_color="gray",
        )
        self.save_button.grid(row=0, column=2, padx=(8, 0))

        self.status_label = ctk.CTkLabel(self, text="Klaar", anchor="w")
        self.status_label.grid(row=8, column=0, padx=24, pady=(8, 2), sticky="ew")
        self.progress = ctk.CTkProgressBar(self, mode="indeterminate")
        self.progress.grid(row=9, column=0, padx=24, pady=(2, 8), sticky="ew")
        self.progress.set(0)

        ctk.CTkLabel(self, text="Voorbeeld van het resultaat (eerste 10 rijen)").grid(
            row=10, column=0, padx=24, pady=(8, 4), sticky="w"
        )
        self.preview_box = ctk.CTkTextbox(self, height=170, wrap="none")
        self.preview_box.grid(row=11, column=0, padx=24, pady=(0, 20), sticky="nsew")
        self.grid_rowconfigure(11, weight=1)
        self._set_textbox(self.preview_box, "De preview verschijnt hier na verwerking.")

    @staticmethod
    def _set_textbox(textbox, text):
        textbox.configure(state="normal")
        textbox.delete("1.0", "end")
        textbox.insert("1.0", text)
        textbox.configure(state="disabled")

    def provider_changed(self, provider):
        settings = PROVIDERS[provider]
        self.api_key_entry.delete(0, "end")
        self.api_key_entry.insert(0, os.getenv(settings["key"], ""))
        self.base_url_entry.delete(0, "end")
        self.base_url_entry.insert(0, os.getenv(settings["url"], settings["default_url"]))
        self.model_entry.delete(0, "end")
        self.model_entry.insert(0, os.getenv(settings["model"], settings["default_model"]))

    def choose_file(self):
        selected = filedialog.askopenfilename(
            title="Kies een Excel-bestand",
            filetypes=[("Excel-bestand", "*.xlsx"), ("Alle bestanden", "*.*")],
        )
        if selected:
            self.file_path = Path(selected)
            self.file_label.configure(text=str(self.file_path))
            self.result_workbook = None
            self.generated_code = None
            self.code_button.configure(state="disabled")
            self.save_button.configure(state="disabled")
            self._set_textbox(self.preview_box, "De preview verschijnt hier na verwerking.")

    def _set_busy(self, busy, status):
        self.busy = busy
        self.status_label.configure(text=status)
        if busy:
            self.progress.start()
            self.process_button.configure(state="disabled")
            self.file_button.configure(state="disabled")
            self.provider_menu.configure(state="disabled")
            self.code_button.configure(state="disabled")
            self.save_button.configure(state="disabled")
        else:
            self.progress.stop()
            self.process_button.configure(state="normal")
            self.file_button.configure(state="normal")
            self.provider_menu.configure(state="normal")
            self.code_button.configure(state="normal" if self.generated_code else "disabled")
            self.save_button.configure(
                state="normal" if self.result_workbook is not None else "disabled"
            )

    def process_file(self):
        if self.busy:
            return
        if not self.file_path:
            messagebox.showwarning("Geen bestand", "Kies eerst een .xlsx-bestand.", parent=self)
            return
        instruction = self.instruction_box.get("1.0", "end").strip()
        if not instruction:
            messagebox.showwarning("Geen instructie", "Vul eerst een instructie in.", parent=self)
            return
        try:
            context_rows = parse_context_rows(self.context_rows_entry.get())
        except ValueError as exc:
            messagebox.showwarning("Ongeldig aantal voorbeeldrijen", str(exc), parent=self)
            return
        provider = self.provider_menu.get()
        if provider == "Ollama (lokaal)":
            privacy_notice = (
                f"Maximaal de kolomnamen en de eerste {context_rows} rijen worden naar de "
                "ingestelde Ollama-server gestuurd. Bij de standaardinstelling is dat "
                "localhost op deze computer. Doorgaan?"
            )
        else:
            privacy_notice = (
                f"Maximaal de kolomnamen en de eerste {context_rows} rijen worden naar de "
                "gekozen API-provider verzonden. De overige Excel-gegevens blijven lokaal. "
                "Zero Data Retention hangt af van je provider, account en overeenkomst. Doorgaan?"
            )
        if not messagebox.askyesno(
            "Voorbeeldgegevens naar AI-provider",
            privacy_notice,
            parent=self,
        ):
            return

        config = {
            "api_key": self.api_key_entry.get(),
            "base_url": self.base_url_entry.get(),
            "model": self.model_entry.get(),
            "provider": provider,
            "context_rows": context_rows,
        }
        source_path = self.file_path
        self.result_workbook = None
        self.generated_code = None
        self._set_busy(True, "Excel wordt lokaal ingelezen; AI genereert code...")
        threading.Thread(
            target=self._process_worker,
            args=(source_path, instruction, config),
            daemon=True,
        ).start()

    def _process_worker(self, source_path, instruction, config):
        try:
            frame = pd.read_excel(source_path, engine="openpyxl")
            result, code = request_transform(
                frame,
                instruction,
                config["api_key"],
                config["base_url"],
                config["model"],
                provider=config["provider"],
                context_rows=config["context_rows"],
                progress_callback=lambda phase, count: self.after(
                    0, self._update_generation_progress, phase, count
                ),
            )
            self.after(0, self._process_succeeded, result, code)
        except Exception as exc:
            self.after(0, self._process_failed, str(exc))

    def _update_generation_progress(self, phase, character_count):
        if phase == "repairing":
            message = f"AI corrigeert code... {character_count:,} tekens ontvangen"
        else:
            message = f"AI genereert code... {character_count:,} tekens ontvangen"
        self.status_label.configure(text=message)

    def _process_succeeded(self, workbook, code):
        self.result_workbook = workbook
        self.generated_code = code
        self._set_textbox(self.preview_box, preview_workbook(workbook))
        self._set_busy(False, f"Klaar - {len(workbook.sheetnames):,} werkbladen aangemaakt.")

    def _process_failed(self, error):
        self._set_busy(False, "Verwerking mislukt.")
        messagebox.showerror("Verwerkingsfout", error, parent=self)

    def show_code(self):
        if not self.generated_code:
            return
        window = ctk.CTkToplevel(self)
        window.title("Gegenereerde Excel-code")
        window.geometry("760x520")
        window.grid_columnconfigure(0, weight=1)
        window.grid_rowconfigure(0, weight=1)
        code_box = ctk.CTkTextbox(window, wrap="none")
        code_box.grid(row=0, column=0, padx=16, pady=16, sticky="nsew")
        code_box.insert("1.0", self.generated_code)
        code_box.configure(state="disabled")
        window.transient(self)

    def save_result(self):
        if self.busy or self.result_workbook is None or self.file_path is None:
            return
        destination = filedialog.asksaveasfilename(
            title="Resultaat opslaan als",
            defaultextension=".xlsx",
            initialfile=f"{self.file_path.stem}_bewerkt.xlsx",
            filetypes=[("Excel-bestand", "*.xlsx")],
        )
        if not destination:
            return
        self._set_busy(True, "Resultaat wordt opgeslagen...")
        threading.Thread(
            target=self._save_worker,
            args=(Path(destination), self.result_workbook),
            daemon=True,
        ).start()

    def _save_worker(self, destination, workbook):
        try:
            workbook.save(destination)
            self.after(0, self._save_succeeded, destination)
        except Exception as exc:
            self.after(0, self._save_failed, str(exc))

    def _save_succeeded(self, destination):
        self._set_busy(False, f"Opgeslagen: {destination}")
        messagebox.showinfo("Opgeslagen", f"Het bestand is opgeslagen:\n{destination}", parent=self)

    def _save_failed(self, error):
        self._set_busy(False, "Opslaan mislukt.")
        messagebox.showerror("Opslagfout", error, parent=self)


if __name__ == "__main__":
    ExcelSorterenApp().mainloop()
