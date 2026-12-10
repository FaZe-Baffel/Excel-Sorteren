import base64
import functools
import hashlib
import io
import logging
import os
import re
import secrets
import threading
import time
from collections import OrderedDict
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from pathlib import Path
from zipfile import BadZipFile

import jwt
from cryptography.fernet import Fernet, InvalidToken as FernetInvalidToken
from flask import (
    Flask,
    Response,
    jsonify,
    request,
    send_file,
    send_from_directory,
    url_for,
)
from openai import OpenAI, OpenAIError
from sqlalchemy import (
    Column,
    DateTime,
    ForeignKey,
    Integer,
    LargeBinary,
    String,
    create_engine,
    desc,
    inspect,
    text,
)
from sqlalchemy.orm import declarative_base, relationship, sessionmaker
from sqlalchemy.pool import StaticPool
from flask_limiter import Limiter
from flask_limiter.util import get_remote_address
from werkzeug.exceptions import NotFound
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash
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
    validate_public_api_base_url,
)


MAX_UPLOAD_BYTES = 25 * 1024 * 1024
MAX_RESULTS = 4
RESULT_TTL_SECONDS = 15 * 60
results = OrderedDict()
results_lock = threading.Lock()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_BYTES
app.config["SQLALCHEMY_ENGINE_OPTIONS"] = {"pool_pre_ping": True}
app.config["RATELIMIT_ENABLED"] = os.getenv("RATELIMIT_ENABLED", "true").strip().lower() in {
    "1",
    "true",
    "yes",
    "on",
}
proxy_hops = int(os.getenv("PROXY_FIX_HOPS", "1"))
app.wsgi_app = ProxyFix(
    app.wsgi_app,
    x_for=proxy_hops,
    x_proto=proxy_hops,
    x_host=proxy_hops,
    x_port=proxy_hops,
    x_prefix=proxy_hops,
)

# Rate limiting per IP-adres; in-memory storage standaard, overrulen via
# RATELIMIT_STORAGE_URI (bijv. redis:// voor productie).
limiter = Limiter(
    key_func=get_remote_address,
    app=app,
    storage_uri=os.getenv("RATELIMIT_STORAGE_URI", "") or "memory://",
)


@limiter.request_filter
def _exempt_preflight_requests():
    # OPTIONS preflight-requests mogen nooit door de rate limiter worden geblokkeerd.
    return request.method == "OPTIONS"


@app.errorhandler(429)
def handle_rate_limit_exceeded(_error):
    return (
        jsonify(error="Te veel verzoeken. Probeer het over een minuut opnieuw."),
        429,
    )

# Gebouwde React SPA (Vite build output, gekopieerd naar /app/static_frontend in Docker).
FRONTEND_DIST_DIR = Path(__file__).resolve().parent / "static_frontend"
logging.basicConfig(level=os.getenv("LOG_LEVEL", "INFO"))
logger = logging.getLogger(__name__)


# --- Database (PostgreSQL via DATABASE_URL, met SQLite als lokale fallback) --

JOB_RETENTION_DAYS = int(os.getenv("JOB_RETENTION_DAYS", "7"))


def _utcnow():
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _database_url():
    url = os.getenv("DATABASE_URL", "").strip()
    if not url:
        url = "sqlite:///app.db"
    if url.startswith("postgres://"):
        url = "postgresql+psycopg://" + url[len("postgres://"):]
    elif url.startswith("postgresql://"):
        url = "postgresql+psycopg://" + url[len("postgresql://"):]
    return url


DATABASE_URL = _database_url()
_engine_kwargs = {}
if DATABASE_URL.startswith("sqlite"):
    _engine_kwargs["connect_args"] = {"check_same_thread": False}
    if ":memory:" in DATABASE_URL:
        _engine_kwargs["poolclass"] = StaticPool
engine = create_engine(
    DATABASE_URL, **app.config["SQLALCHEMY_ENGINE_OPTIONS"], **_engine_kwargs
)
SessionLocal = sessionmaker(bind=engine, autoflush=False, expire_on_commit=False)
Base = declarative_base()


@contextmanager
def db_session():
    session = SessionLocal()
    try:
        yield session
        session.commit()
    except Exception:
        session.rollback()
        raise
    finally:
        session.close()


class User(Base):
    __tablename__ = "users"

    id = Column(Integer, primary_key=True)
    email = Column(String(255), unique=True, nullable=False, index=True)
    password_hash = Column(String(255), nullable=False)
    created_at = Column(DateTime, nullable=False, default=_utcnow)


class UserConfig(Base):
    __tablename__ = "user_configs"

    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), nullable=False, unique=True)
    provider = Column(String(100), nullable=False)
    base_url = Column(String(1024), nullable=False)
    model = Column(String(255), nullable=False)
    encrypted_api_key = Column(LargeBinary, nullable=False)
    key_hint = Column(String(16), nullable=False)
    updated_at = Column(DateTime, nullable=False, default=_utcnow, onupdate=_utcnow)

    user = relationship("User", backref="config")


class ProcessingJob(Base):
    __tablename__ = "processing_jobs"

    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), nullable=True, index=True)
    source_filename = Column(String(255), nullable=False)
    output_filename = Column(String(255), nullable=False)
    macro_filename = Column(String(255), nullable=False)
    provider = Column(String(100), nullable=False)
    model = Column(String(255), nullable=False)
    custom_instructions = Column(String(6000), nullable=True)
    xlsx_data = Column(LargeBinary, nullable=False)
    bas_data = Column(LargeBinary, nullable=False)
    expires_at = Column(DateTime, nullable=False)
    created_at = Column(DateTime, nullable=False, default=_utcnow, index=True)

    user = relationship("User", backref="jobs")


_db_ready = False


def init_db():
    global _db_ready
    Base.metadata.create_all(engine)
    _ensure_processing_job_columns()
    _db_ready = True


def _ensure_processing_job_columns():
    # Bestaande databases missen mogelijk kolommen die later zijn toegevoegd.
    inspector = inspect(engine)
    if "processing_jobs" not in inspector.get_table_names():
        return
    columns = {column["name"] for column in inspector.get_columns("processing_jobs")}
    if "custom_instructions" not in columns:
        with engine.begin() as connection:
            connection.execute(
                text(
                    "ALTER TABLE processing_jobs "
                    "ADD COLUMN custom_instructions VARCHAR(6000)"
                )
            )


def _ensure_db():
    if not _db_ready:
        init_db()


try:
    init_db()
except Exception:
    logger.exception(
        "Database-tabels aanmaken mislukt bij het opstarten; "
        "wordt opnieuw geprobeerd bij het eerste databaseverzoek."
    )


# --- Versleuteling van BYOK API-keys met Fernet ------------------------------

_EPHEMERAL_MASTER_KEY = Fernet.generate_key().decode("ascii")
_fernet_cache = {}
_warned_missing_master_key = False


def _master_key_bytes():
    global _warned_missing_master_key
    raw = os.getenv("ENCRYPTION_MASTER_KEY", "").strip()
    if not raw:
        if not _warned_missing_master_key:
            logger.warning(
                "ENCRYPTION_MASTER_KEY is niet ingesteld; er wordt een tijdelijke "
                "sleutel gebruikt waardoor versleutelde data na een herstart "
                "niet meer leesbaar zijn. Stel ENCRYPTION_MASTER_KEY in voor productie."
            )
            _warned_missing_master_key = True
        raw = _EPHEMERAL_MASTER_KEY
    try:
        decoded = base64.urlsafe_b64decode(raw.encode("ascii"))
        if len(decoded) == 32:
            return raw.encode("ascii")
    except (ValueError, UnicodeEncodeError):
        pass
    return base64.urlsafe_b64encode(hashlib.sha256(raw.encode("utf-8")).digest())


def _get_fernet():
    key = _master_key_bytes()
    fernet = _fernet_cache.get(key)
    if fernet is None:
        fernet = Fernet(key)
        _fernet_cache[key] = fernet
    return fernet


def encrypt_api_key(plaintext):
    return _get_fernet().encrypt(plaintext.encode("utf-8"))


def decrypt_api_key(blob):
    return _get_fernet().decrypt(bytes(blob)).decode("utf-8")


# --- JWT-authenticatie --------------------------------------------------------

JWT_ALGORITHM = "HS256"
JWT_TTL = timedelta(hours=int(os.getenv("JWT_TTL_HOURS", "24")))
_EPHEMERAL_JWT_SECRET = secrets.token_urlsafe(48)
_warned_missing_jwt_secret = False


def _jwt_secret():
    global _warned_missing_jwt_secret
    secret = os.getenv("JWT_SECRET", "").strip()
    if not secret:
        if not _warned_missing_jwt_secret:
            logger.warning(
                "JWT_SECRET is niet ingesteld; er wordt een tijdelijke sleutel "
                "gebruikt waardoor tokens na een herstart ongeldig zijn. "
                "Stel JWT_SECRET in voor productie."
            )
            _warned_missing_jwt_secret = True
        secret = _EPHEMERAL_JWT_SECRET
    return secret


def create_access_token(user):
    now = _utcnow()
    payload = {
        "sub": str(user.id),
        "email": user.email,
        "iat": now,
        "exp": now + JWT_TTL,
    }
    return jwt.encode(payload, _jwt_secret(), algorithm=JWT_ALGORITHM)


def _user_id_from_token():
    auth_header = request.headers.get("Authorization", "")
    if not auth_header.startswith("Bearer "):
        return None
    token = auth_header[len("Bearer "):].strip()
    if not token:
        return None
    try:
        payload = jwt.decode(
            token,
            _jwt_secret(),
            algorithms=[JWT_ALGORITHM],
            options={"require": ["exp"]},
        )
    except jwt.PyJWTError:
        return None
    try:
        return int(payload.get("sub"))
    except (TypeError, ValueError):
        return None


def login_required(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        _ensure_db()
        user_id = _user_id_from_token()
        if user_id is None:
            return jsonify(error="Authenticatie vereist. Meld je aan om door te gaan."), 401
        with db_session() as session:
            user = session.get(User, user_id)
            if user is None:
                return jsonify(error="Authenticatie vereist. Meld je aan om door te gaan."), 401
            return view(session, user, *args, **kwargs)

    return wrapped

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
    response.headers["Strict-Transport-Security"] = (
        "max-age=31536000; includeSubDomains"
    )
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; "
        "script-src 'self' 'unsafe-inline'; "
        "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; "
        "font-src 'self' https://fonts.gstatic.com data:; "
        "img-src 'self' data: blob:; "
        "connect-src 'self' https://api.openai.com https://api.mistral.ai "
        "https://*.openai.azure.com; "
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


def _frontend_missing_page():
    """Statische fallbackpagina als de gebouwde React SPA (static_frontend/) ontbreekt."""
    html = (
        "<!doctype html><html lang='nl'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width, initial-scale=1'>"
        "<title>Excel Sorteren</title></head><body>"
        "<h1>Frontend build ontbreekt</h1>"
        "<p>De gebouwde React-frontend is niet gevonden in <code>static_frontend/</code>. "
        "Bouw de frontend met <code>npm run build</code> in <code>frontend/</code> en "
        "kopieer <code>frontend/dist</code> naar <code>static_frontend/</code>, "
        "of gebruik de Docker-image waarin dit automatisch gebeurt.</p>"
        "</body></html>"
    )
    return Response(html, mimetype="text/html")


def _serve_spa_index():
    index_html = FRONTEND_DIST_DIR / "index.html"
    if index_html.is_file():
        return send_file(index_html, mimetype="text/html")
    return None


@app.get("/")
def index():
    spa_response = _serve_spa_index()
    if spa_response is not None:
        return spa_response
    return _frontend_missing_page()


@app.get("/<path:filename>")
def serve_frontend_asset(filename):
    if filename == "api" or filename.startswith("api/"):
        return jsonify(error="Onbekend API-endpoint."), 404
    try:
        return send_from_directory(FRONTEND_DIST_DIR, filename)
    except NotFound:
        spa_response = _serve_spa_index()
        if spa_response is not None:
            return spa_response
        return _frontend_missing_page()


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
@limiter.limit("15 per minute")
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
        validate_public_api_base_url(base_url)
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


EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
MIN_PASSWORD_LENGTH = 8


def _user_payload(user):
    return {
        "id": user.id,
        "email": user.email,
        "created_at": user.created_at.isoformat() if user.created_at else None,
    }


@app.post("/api/auth/register")
@limiter.limit("10 per minute")
def register():
    _ensure_db()
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify(error="Verstuur gebruikersgegevens als JSON."), 400
    email = str(payload.get("email", "")).strip().lower()
    password = payload.get("password")
    if not EMAIL_RE.match(email):
        return jsonify(error="Vul een geldig e-mailadres in."), 400
    if not isinstance(password, str) or len(password) < MIN_PASSWORD_LENGTH:
        return jsonify(
            error=f"Het wachtwoord moet minimaal {MIN_PASSWORD_LENGTH} tekens bevatten."
        ), 400
    with db_session() as session:
        if session.query(User).filter_by(email=email).first() is not None:
            return jsonify(error="Er bestaat al een account met dit e-mailadres."), 409
        user = User(email=email, password_hash=generate_password_hash(password))
        session.add(user)
        session.flush()
        token = create_access_token(user)
        return jsonify(token=token, token_type="Bearer", user=_user_payload(user)), 201


@app.post("/api/auth/login")
@limiter.limit("10 per minute")
def login():
    _ensure_db()
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify(error="Verstuur gebruikersgegevens als JSON."), 400
    email = str(payload.get("email", "")).strip().lower()
    password = payload.get("password")
    if not isinstance(password, str) or not email:
        return jsonify(error="Vul je e-mailadres en wachtwoord in."), 400
    with db_session() as session:
        user = session.query(User).filter_by(email=email).first()
        if user is None or not check_password_hash(user.password_hash, password):
            return jsonify(error="Onjuiste inloggegevens."), 401
        token = create_access_token(user)
        return jsonify(token=token, token_type="Bearer", user=_user_payload(user))


def _config_payload(config):
    return {
        "provider": config.provider,
        "base_url": config.base_url,
        "model": config.model,
        "has_key": True,
        "key_hint": config.key_hint,
    }


@app.get("/api/user/config")
@login_required
def get_user_config(session, user):
    config = session.query(UserConfig).filter_by(user_id=user.id).first()
    if config is None:
        return jsonify(has_key=False)
    return jsonify(**_config_payload(config))


@app.put("/api/user/config")
@login_required
def put_user_config(session, user):
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify(error="Verstuur providerinstellingen als JSON."), 400
    provider = payload.get("provider")
    base_url = payload.get("base_url")
    model = payload.get("model")
    api_key = payload.get("api_key")
    if not isinstance(provider, str) or not _provider_is_available(provider):
        return jsonify(error="Kies een ondersteunde AI-provider."), 400
    if not isinstance(base_url, str) or not base_url.strip():
        return jsonify(error="Vul een API-basis-URL in."), 400
    if not isinstance(model, str) or not model.strip():
        return jsonify(error="Vul een modelnaam of Azure-deploymentnaam in."), 400
    if not isinstance(api_key, str) or not api_key.strip():
        return jsonify(error="Vul een API-key in."), 400
    try:
        validate_api_base_url(base_url, provider)
    except ValueError as exc:
        return jsonify(error=str(exc)), 400

    stripped_key = api_key.strip()
    config = session.query(UserConfig).filter_by(user_id=user.id).first()
    if config is None:
        config = UserConfig(user_id=user.id)
        session.add(config)
    config.provider = provider
    config.base_url = base_url.strip()
    config.model = model.strip()
    config.encrypted_api_key = encrypt_api_key(stripped_key)
    config.key_hint = stripped_key[-4:]
    return jsonify(**_config_payload(config))


def _job_payload(job):
    return {
        "id": job.id,
        "source_filename": job.source_filename,
        "output_filename": job.output_filename,
        "macro_filename": job.macro_filename,
        "provider": job.provider,
        "model": job.model,
        "custom_instructions": job.custom_instructions,
        "created_at": job.created_at.isoformat() if job.created_at else None,
        "expires_at": job.expires_at.isoformat() if job.expires_at else None,
        "download_url": url_for("download_job", job_id=job.id, artifact="workbook"),
        "macro_download_url": url_for("download_job", job_id=job.id, artifact="macro"),
    }


@app.get("/api/user/history")
@login_required
def get_user_history(session, user):
    jobs = (
        session.query(ProcessingJob)
        .filter(ProcessingJob.user_id == user.id, ProcessingJob.expires_at > _utcnow())
        .order_by(desc(ProcessingJob.created_at), desc(ProcessingJob.id))
        .limit(10)
        .all()
    )
    return jsonify(jobs=[_job_payload(job) for job in jobs])


@app.get("/api/jobs/<int:job_id>/download")
@login_required
def download_job(session, user, job_id):
    artifact_name = request.args.get("artifact", "workbook")
    job = session.get(ProcessingJob, job_id)
    if job is None or job.user_id != user.id:
        return jsonify(error="Deze download bestaat niet."), 404
    if job.expires_at <= _utcnow():
        return jsonify(error="Deze download is verlopen. Verwerk het bestand opnieuw."), 404
    if artifact_name == "macro":
        content = job.bas_data
        filename = job.macro_filename
        mimetype = "text/plain; charset=us-ascii"
    else:
        content = job.xlsx_data
        filename = job.output_filename
        mimetype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return send_file(
        io.BytesIO(bytes(content)),
        mimetype=mimetype,
        as_attachment=True,
        download_name=filename,
        max_age=0,
    )


@app.post("/api/process")
@limiter.limit("10 per minute")
@limiter.limit("60 per hour")
def process_upload():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return jsonify(error="Kies eerst een .xlsx-bestand."), 400
    if Path(upload.filename).suffix.lower() != ".xlsx":
        return jsonify(error="Alleen .xlsx-bestanden worden ondersteund."), 400
    upload_bytes = upload.read()
    if len(upload_bytes) < 4 or upload_bytes[:4] != b"PK\x03\x04":
        return jsonify(
            error="Het bestand is geen geldige .xlsx (ZIP-inhoud ontbreekt)."
        ), 400

    user_id = _user_id_from_token()
    stored_config = None
    if user_id is not None:
        try:
            _ensure_db()
            with db_session() as session:
                if session.get(User, user_id) is not None:
                    config = session.query(UserConfig).filter_by(user_id=user_id).first()
                    if config is not None:
                        stored_config = {
                            "provider": config.provider,
                            "base_url": config.base_url,
                            "model": config.model,
                            "api_key": None,
                        }
                        try:
                            stored_config["api_key"] = decrypt_api_key(config.encrypted_api_key)
                        except FernetInvalidToken:
                            logger.warning(
                                "Opgeslagen API-key van gebruiker %s kon niet worden "
                                "ontsleuteld (ENCRYPTION_MASTER_KEY gewijzigd?).",
                                user_id,
                            )
        except Exception:
            logger.exception("Opgeslagen providerinstellingen ophalen mislukt")
            user_id = None

    provider = request.form.get("provider", "")
    if not provider and stored_config is not None:
        provider = stored_config["provider"]
    if not _provider_is_available(provider):
        return jsonify(error="Kies een ondersteunde AI-provider."), 400

    api_key = request.form.get("api_key", "")
    try:
        context_rows = parse_context_rows(request.form.get("context_rows", "3"))
        custom_instructions = request.form.get("custom_instructions", "").strip()[:6000]
        prompt_mode = request.form.get("prompt_mode", "recommended").strip()
        if prompt_mode not in ("recommended", "custom_only"):
            prompt_mode = "recommended"
        if prompt_mode == "custom_only" and not custom_instructions:
            return jsonify(
                error="Vul een eigen prompt in wanneer je kiest voor 'Volledig eigen prompt'."
            ), 400
        base_url = request.form.get("base_url", "").strip()
        model = request.form.get("model", "").strip()
        if stored_config is not None:
            if not base_url:
                base_url = stored_config["base_url"]
            if not model:
                model = stored_config["model"]
            if not api_key.strip() and stored_config["api_key"]:
                api_key = stored_config["api_key"]

        if base_url:
            try:
                validate_public_api_base_url(base_url)
            except ValueError as exc:
                return jsonify(error=str(exc)), 400

        source = io.BytesIO(upload_bytes)
        frame = load_source_dataframe(source)
        workbook, generated_code = request_transform(
            frame,
            "",
            api_key,
            base_url,
            model,
            provider=provider,
            context_rows=context_rows,
            custom_instructions=custom_instructions or None,
            prompt_mode=prompt_mode,
        )
        if prompt_mode == "custom_only":
            # Zonder de vaste CRM-structuur zijn de standaardmacro's niet van toepassing.
            macro_code = (
                'Attribute VB_Name = "ExcelSorterenAutomatisering"\r\n'
                "Option Explicit\r\n"
                "' In de modus 'Volledig eigen prompt' zijn geen vaste CRM-macro's van toepassing.\r\n"
                "' Voeg hier handmatig eigen macro's toe als je die nodig hebt.\r\n"
            )
        else:
            macro_code = request_vba_module(
                api_key,
                base_url,
                model,
                provider=provider,
                custom_instructions=custom_instructions or None,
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

        job_id = None
        if user_id is not None:
            try:
                with db_session() as session:
                    # Ruim verlopen jobs op zodat gevoelige data en bestanden
                    # nooit langer dan de bewaartermijn in de database staan.
                    session.query(ProcessingJob).filter(
                        ProcessingJob.expires_at < _utcnow()
                    ).delete(synchronize_session=False)
                    job = ProcessingJob(
                        user_id=user_id,
                        source_filename=(secure_filename(upload.filename) or upload.filename)[:255],
                        output_filename=download_name[:255],
                        macro_filename=macro_name[:255],
                        provider=provider,
                        model=model,
                        custom_instructions=custom_instructions or None,
                        xlsx_data=output_bytes,
                        bas_data=macro_bytes,
                        expires_at=_utcnow() + timedelta(days=JOB_RETENTION_DAYS),
                    )
                    session.add(job)
                    session.flush()
                    job_id = job.id
            except Exception:
                logger.exception("ProcessingJob opslaan in de database mislukt")

        response_payload = dict(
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
        if job_id is not None:
            response_payload["job_id"] = job_id
        return jsonify(**response_payload)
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


@app.errorhandler(413)
def handle_upload_too_large(_error):
    return jsonify(error="Bestand is te groot (maximaal 25 MB)."), 413


if __name__ == "__main__":
    host = os.getenv("WEB_HOST", "127.0.0.1")
    port = int(os.getenv("WEB_PORT", "8000"))
    app.run(host=host, port=port, debug=False, threaded=True)
