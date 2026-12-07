import io
import logging
import os
import secrets
import threading
import time
from collections import OrderedDict
from pathlib import Path
from zipfile import BadZipFile

from flask import Flask, jsonify, render_template, request, send_file, url_for
from openai import OpenAI, OpenAIError
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.utils import secure_filename
from openpyxl.utils.exceptions import InvalidFileException

from main import (
    PROVIDERS,
    load_source_dataframe,
    parse_context_rows,
    preview_workbook,
    request_transform,
    request_vba_module,
    validate_api_base_url,
)


MAX_UPLOAD_BYTES = 25 * 1024 * 1024
MAX_RESULTS = 4
RESULT_TTL_SECONDS = 15 * 60
results = OrderedDict()
results_lock = threading.Lock()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_BYTES
proxy_hops = int(os.getenv("PROXY_FIX_HOPS", "1"))
app.wsgi_app = ProxyFix(
    app.wsgi_app,
    x_for=proxy_hops,
    x_proto=proxy_hops,
    x_host=proxy_hops,
    x_port=proxy_hops,
    x_prefix=proxy_hops,
)
logging.basicConfig(level=os.getenv("LOG_LEVEL", "INFO"))
logger = logging.getLogger(__name__)

MACRO_IMPORT_STEPS = [
    "Download het verwerkte .xlsx-bestand en het bijbehorende .bas-bestand.",
    "Open het .xlsx-bestand in Excel voor Windows of Mac en controleer de inhoud.",
    "Bekijk alle VBA-broncode in de webapp en test bij voorkeur op een kopie. Importeer alleen code die je vertrouwt.",
    "Maak zo nodig het tabblad Ontwikkelaars zichtbaar via Excel-instellingen voor het lint.",
    "Open de VBA-editor met Alt+F11 (Windows) of Option+F11 (Mac).",
    "Kies in de VBA-editor Bestand > Bestand importeren en selecteer het .bas-bestand.",
    "Sluit de editor en kies in Excel Bestand > Opslaan als > Excel-werkmap met macro's (*.xlsm).",
    "Sluit en open het .xlsm-bestand opnieuw. Schakel macro's alleen in als je de code hebt gecontroleerd.",
    "Voer een macro handmatig uit via Ontwikkelaars > Macro's: VoegNieuwBedrijfToe of RegistreerContactmoment.",
]


@app.after_request
def set_response_headers(response):
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; style-src 'self' 'unsafe-inline'; "
        "script-src 'self' 'unsafe-inline'; connect-src 'self'; "
        "img-src 'self' data:; "
        "frame-ancestors 'self' https://www.figma.com https://figma.com"
    )
    allowed_origins = {
        origin.strip()
        for origin in os.getenv("CORS_ALLOW_ORIGINS", "*").split(",")
        if origin.strip()
    }
    request_origin = request.headers.get("Origin")
    if "*" in allowed_origins:
        response.headers["Access-Control-Allow-Origin"] = "*"
    elif request_origin in allowed_origins:
        response.headers["Access-Control-Allow-Origin"] = request_origin
        response.vary.add("Origin")
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    return response


@app.before_request
def handle_api_preflight():
    if request.path.startswith("/api/") and request.method == "OPTIONS":
        return "", 204
    return None


def _cloud_mode_enabled():
    return os.getenv("CLOUD_MODE", "").strip().lower() in {
        "1",
        "true",
        "yes",
        "on",
    }


def _provider_is_available(provider):
    return provider in PROVIDERS and not (
        _cloud_mode_enabled() and provider == "Ollama (lokaal)"
    )


def _redact_api_key(message, api_key):
    secret = api_key.strip() if isinstance(api_key, str) else ""
    if secret:
        return message.replace(secret, "[REDACTED]")
    return message


@app.get("/")
def index():
    return render_template(
        "index.html",
        providers=PROVIDERS,
        defaults={
            name: {
                "url": os.getenv(settings["url"], settings["default_url"]),
                "model": os.getenv(settings["model"], settings["default_model"]),
            }
            for name, settings in PROVIDERS.items()
        },
    )


def _prune_results(now):
    expired = [
        result_id
        for result_id, result in results.items()
        if now - result["created"] >= RESULT_TTL_SECONDS
    ]
    for result_id in expired:
        results.pop(result_id, None)


@app.get("/api/providers")
def list_providers():
    providers = {
        name: {
            "url": os.getenv(settings["url"], settings["default_url"]),
            "model": os.getenv(settings["model"], settings["default_model"]),
        }
        for name, settings in PROVIDERS.items()
        if _provider_is_available(name)
    }
    return jsonify(providers=providers)


@app.post("/api/test-key")
def test_api_key():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify(error="Verstuur providerinstellingen als JSON."), 400

    provider = payload.get("provider")
    api_key = payload.get("api_key", "")
    base_url = payload.get("base_url")
    model = payload.get("model")
    if not isinstance(provider, str) or not _provider_is_available(provider):
        return jsonify(error="Kies een ondersteunde AI-provider."), 400
    if not isinstance(api_key, str):
        return jsonify(error="De API-key moet tekst zijn."), 400
    if not isinstance(base_url, str) or not base_url.strip():
        return jsonify(error="Vul een API-basis-URL in."), 400
    if not isinstance(model, str) or not model.strip():
        return jsonify(error="Vul een modelnaam of Azure-deploymentnaam in."), 400
    if not api_key.strip() and provider != "Ollama (lokaal)":
        return jsonify(error="Vul een API-key in."), 400

    try:
        validate_api_base_url(base_url, provider)
    except ValueError as exc:
        return jsonify(error=str(exc)), 400

    try:
        client = OpenAI(
            api_key=api_key.strip() or "ollama",
            base_url=base_url.strip().rstrip("/"),
            timeout=30.0,
        )
        client.chat.completions.create(
            model=model.strip(),
            messages=[{"role": "user", "content": "Reply with OK."}],
            max_tokens=1,
        )
    except OpenAIError:
        return jsonify(
            error="API-key of model kon niet worden gevalideerd. Controleer de instellingen."
        ), 422
    return jsonify(valid=True)


@app.post("/api/process")
def process_upload():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return jsonify(error="Kies eerst een .xlsx-bestand."), 400
    if Path(upload.filename).suffix.lower() != ".xlsx":
        return jsonify(error="Alleen .xlsx-bestanden worden ondersteund."), 400

    provider = request.form.get("provider", "")
    if not _provider_is_available(provider):
        return jsonify(error="Kies een ondersteunde AI-provider."), 400

    api_key = request.form.get("api_key", "")
    try:
        context_rows = parse_context_rows(request.form.get("context_rows", "3"))
        base_url = request.form.get("base_url", "").strip()
        model = request.form.get("model", "").strip()

        source = io.BytesIO(upload.read())
        frame = load_source_dataframe(source)
        workbook, generated_code = request_transform(
            frame,
            "",
            api_key,
            base_url,
            model,
            provider=provider,
            context_rows=context_rows,
        )
        macro_code = request_vba_module(
            api_key,
            base_url,
            model,
            provider=provider,
        )

        output = io.BytesIO()
        workbook.save(output)
        output_bytes = output.getvalue()
        macro_bytes = macro_code.encode("ascii")
        if len(output_bytes) + len(macro_bytes) > MAX_UPLOAD_BYTES:
            return jsonify(
                error="De resultaten zijn samen groter dan de maximale downloadgrootte van 25 MB."
            ), 413

        result_id = secrets.token_urlsafe(24)
        source_name = secure_filename(Path(upload.filename).stem) or "excel"
        download_name = f"{source_name}_bewerkt.xlsx"
        macro_name = f"{source_name}_macros.bas"
        with results_lock:
            now = time.monotonic()
            _prune_results(now)
            while len(results) >= MAX_RESULTS:
                results.popitem(last=False)
            results[result_id] = {
                "created": now,
                "artifacts": {
                    "workbook": {
                        "filename": download_name,
                        "content": output_bytes,
                        "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    },
                    "macro": {
                        "filename": macro_name,
                        "content": macro_bytes,
                        "mimetype": "text/plain; charset=us-ascii",
                    },
                },
            }

        return jsonify(
            preview=preview_workbook(workbook),
            code=generated_code,
            macro_code=macro_code,
            macro_instructions=MACRO_IMPORT_STEPS,
            download_url=url_for("download_result", result_id=result_id),
            download_absolute_url=url_for(
                "download_result", result_id=result_id, _external=True
            ),
            macro_download_url=url_for(
                "download_result", result_id=result_id, artifact="macro"
            ),
            macro_download_absolute_url=url_for(
                "download_result",
                result_id=result_id,
                artifact="macro",
                _external=True,
            ),
            filename=download_name,
            macro_filename=macro_name,
        )
    except (ValueError, BadZipFile, InvalidFileException, OpenAIError) as exc:
        if isinstance(exc, OpenAIError):
            safe_error = (
                "De AI-provider kon de verwerking niet voltooien. "
                "Controleer de providerinstellingen en probeer het opnieuw."
            )
        else:
            safe_error = _redact_api_key(str(exc), api_key)
        logger.info("Excelverwerking mislukt (%s)", type(exc).__name__)
        return jsonify(error=safe_error), 422


@app.get("/api/download/<result_id>")
def download_result(result_id):
    artifact_name = request.args.get("artifact", "workbook")
    with results_lock:
        now = time.monotonic()
        _prune_results(now)
        result = results.get(result_id)
        if result is None:
            return jsonify(error="Deze download is verlopen. Verwerk het bestand opnieuw."), 404
        artifact = result["artifacts"].get(artifact_name)
        if artifact is None:
            return jsonify(error="Dit downloadbestand bestaat niet."), 404
        results.move_to_end(result_id)

    return send_file(
        io.BytesIO(artifact["content"]),
        mimetype=artifact["mimetype"],
        as_attachment=True,
        download_name=artifact["filename"],
        max_age=0,
    )


@app.errorhandler(RequestEntityTooLarge)
def handle_upload_too_large(_error):
    return jsonify(error="Het bestand is groter dan de maximale uploadgrootte van 25 MB."), 413


if __name__ == "__main__":
    host = os.getenv("WEB_HOST", "127.0.0.1")
    port = int(os.getenv("WEB_PORT", "8000"))
    app.run(host=host, port=port, debug=False, threaded=True)
