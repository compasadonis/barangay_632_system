import os
import secrets
import time
from datetime import timedelta


def _is_production_environment():
    environment_name = (
        os.environ.get("BRGY_ENV")
        or os.environ.get("FLASK_ENV")
        or ""
    ).strip().lower()
    if environment_name in {"production", "prod"}:
        return True

    # Common managed-hosting markers.  On these platforms the local filesystem
    # may be temporary or each instance may have its own copy, so a file-based
    # secret must never be used as the production session key.
    return any(
        os.environ.get(marker)
        for marker in (
            "RENDER",
            "RAILWAY_ENVIRONMENT",
            "DYNO",
            "K_SERVICE",
            "WEBSITE_INSTANCE_ID",
            "FLY_APP_NAME",
        )
    )


def _configured_secret_key():
    configured = (
        os.environ.get("BRGY_SECRET")
        or os.environ.get("SECRET_KEY")
        or ""
    ).strip()
    if configured and len(configured) < 32:
        raise RuntimeError(
            "BRGY_SECRET must contain at least 32 characters. "
            "Generate one with: python -c \"import secrets; "
            "print(secrets.token_urlsafe(64))\""
        )
    return configured or None


def _load_secret_key(base_dir):
    configured = _configured_secret_key()
    if configured:
        return configured

    if _is_production_environment():
        raise RuntimeError(
            "BRGY_SECRET is required in production. Set one permanent value "
            "in the hosting environment and keep the same value across every "
            "server instance and deployment."
        )

    instance_dir = os.path.join(base_dir, "instance")
    secret_path = os.path.join(instance_dir, "secret.key")
    os.makedirs(instance_dir, exist_ok=True)

    try:
        with open(secret_path, "r", encoding="utf-8") as secret_file:
            existing = secret_file.read().strip()
            if existing:
                return existing
    except FileNotFoundError:
        pass
    except OSError as error:
        raise RuntimeError(
            "The local session secret could not be read. Set BRGY_SECRET to "
            "one permanent value before starting the application."
        ) from error

    generated = secrets.token_urlsafe(48)
    try:
        # O_EXCL prevents two local server processes from generating different
        # secrets during the same first startup.
        descriptor = os.open(
            secret_path,
            os.O_WRONLY | os.O_CREAT | os.O_EXCL,
            0o600,
        )
        with os.fdopen(descriptor, "w", encoding="utf-8") as secret_file:
            secret_file.write(generated)
        return generated
    except FileExistsError:
        # Another process created the key first. Read and use exactly that key.
        for _ in range(20):
            try:
                with open(secret_path, "r", encoding="utf-8") as secret_file:
                    existing = secret_file.read().strip()
                    if existing:
                        return existing
            except OSError:
                pass
            time.sleep(0.01)
        raise RuntimeError(
            "The local session secret was created but could not be read. "
            "Restart the application or set BRGY_SECRET."
        )
    except OSError as error:
        raise RuntimeError(
            "The local session secret could not be saved. Set BRGY_SECRET to "
            "one permanent value before starting the application."
        ) from error

class Config:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    SQLALCHEMY_DATABASE_URI = 'sqlite:///' + os.path.join(BASE_DIR, 'database', 'brgy.db')
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    SECRET_KEY = _load_secret_key(BASE_DIR)
    SESSION_COOKIE_NAME = os.environ.get("BRGY_SESSION_COOKIE_NAME", "brgy632_session")
    SESSION_COOKIE_HTTPONLY = True
    SESSION_COOKIE_SAMESITE = "Lax"
    SESSION_COOKIE_SECURE = os.environ.get("BRGY_SECURE_COOKIE", "0") == "1"
    PREFERRED_URL_SCHEME = "https" if SESSION_COOKIE_SECURE else "http"
    PERMANENT_SESSION_LIFETIME = timedelta(minutes=30)
    MAX_CONTENT_LENGTH = 25 * 1024 * 1024
