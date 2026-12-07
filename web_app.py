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
from openai import OpenAIError
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename
from openpyxl.utils.exceptions import InvalidFileException

from main import (
    PROVIDERS,
    load_source_dataframe,
    parse_context_rows,
    preview_workbook,
    request_transform,
    request_vba_module,
)


MAX_UPLOAD_BYTES = 25 * 1024 * 1024
MAX_RESULTS = 4
RESULT_TTL_SECONDS = 15 * 60
results = OrderedDict()
results_lock = threading.Lock()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_BYTES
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
    return response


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


@app.post("/api/process")
def process_upload():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return jsonify(error="Kies eerst een .xlsx-bestand."), 400
    if Path(upload.filename).suffix.lower() != ".xlsx":
        return jsonify(error="Alleen .xlsx-bestanden worden ondersteund."), 400

    provider = request.form.get("provider", "")
    if provider not in PROVIDERS:
        return jsonify(error="Kies een ondersteunde AI-provider."), 400

    try:
        context_rows = parse_context_rows(request.form.get("context_rows", "3"))
        base_url = request.form.get("base_url", "").strip()
        model = request.form.get("model", "").strip()
        api_key = request.form.get("api_key", "")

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
            macro_download_url=url_for(
                "download_result", result_id=result_id, artifact="macro"
            ),
            filename=download_name,
            macro_filename=macro_name,
        )
    except (ValueError, BadZipFile, InvalidFileException, OpenAIError) as exc:
        logger.info("Excelverwerking mislukt: %s", exc)
        return jsonify(error=str(exc)), 422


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
