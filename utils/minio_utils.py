"""
MinIO upload helpers for generated PPTX files.

This module is intentionally independent from the PowerPoint generation logic.
The open-source MCP server continues to create and save presentations; these
helpers only handle object naming, MinIO upload, and presigned download URLs.
"""
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
import os
import posixpath
import re
import tempfile
from typing import Dict, Optional
from urllib.parse import urlparse


PPTX_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


@dataclass
class EndpointSettings:
    endpoint: str
    secure: bool


@dataclass
class MinioUploadConfig:
    upload_endpoint: str
    upload_secure: bool
    access_key: str
    secret_key: str
    bucket_name: str
    public_endpoint: Optional[str]
    public_secure: Optional[bool]
    presign_expires_seconds: int
    object_prefix: str
    work_dir: str
    cleanup_local: bool


def _skill_root_dir() -> str:
    return os.path.abspath(os.path.join(os.path.dirname(__file__), os.pardir))


def _default_env_file_candidates(env: Dict[str, str]) -> list:
    explicit = env.get("PPTX_MINIO_ENV_FILE")
    candidates = []
    if explicit:
        candidates.append(explicit)

    cwd = os.getcwd()
    home = os.path.expanduser("~")
    skill_root = _skill_root_dir()

    candidates.extend([
        os.path.join(cwd, ".env"),
        os.path.join(cwd, "pptx-minio.env"),
        os.path.join(home, ".codex", "pptx-minio.env"),
        "/etc/pptx-minio.env",
        os.path.join(skill_root, "pptx-minio.env"),
        os.path.join(skill_root, "pptx-minio.env.example"),
    ])
    return candidates


def _resolve_placeholder(value: str, env: Dict[str, str]) -> str:
    pattern = re.compile(r"\$\{([A-Za-z_][A-Za-z0-9_]*)(?::([^}]*))?\}")

    def replace(match):
        name = match.group(1)
        default = match.group(2) or ""
        return env.get(name, default)

    return pattern.sub(replace, value)


def parse_env_file(file_path: str, base_env: Optional[Dict[str, str]] = None) -> Dict[str, str]:
    values = {}
    env = dict(base_env or {})

    with open(file_path, "r", encoding="utf-8-sig") as env_file:
        for raw_line in env_file:
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            if not key:
                continue
            resolved = _resolve_placeholder(value, {**env, **values})
            values[key] = resolved

    return values


def load_env_files(env: Optional[Dict[str, str]] = None) -> Dict[str, str]:
    system_env = dict(os.environ if env is None else env)
    file_values = {}

    for candidate in _default_env_file_candidates(system_env):
        expanded = os.path.expanduser(os.path.expandvars(candidate))
        if os.path.isfile(expanded):
            file_values.update(parse_env_file(expanded, {**file_values, **system_env}))

    merged = {**file_values, **system_env}
    return merged


def parse_bool(value: Optional[str], default: bool = False) -> bool:
    if value is None or str(value).strip() == "":
        return default
    return str(value).strip().lower() in {"1", "true", "yes", "y", "on"}


def parse_endpoint(endpoint: str, port: Optional[str] = None, use_ssl: Optional[str] = None) -> EndpointSettings:
    if not endpoint or not str(endpoint).strip():
        raise ValueError("MINIO_ENDPOINT is required")

    raw = str(endpoint).strip()
    parsed = urlparse(raw if "://" in raw else f"//{raw}", scheme="")

    if parsed.scheme in {"http", "https"}:
        secure = parsed.scheme == "https"
    else:
        secure = parse_bool(use_ssl, True)

    host = parsed.netloc or parsed.path
    host = host.strip("/")
    if not host:
        raise ValueError("MINIO_ENDPOINT is invalid")

    if port and ":" not in host:
        host = f"{host}:{str(port).strip()}"

    return EndpointSettings(endpoint=host, secure=secure)


def load_minio_config(env: Optional[Dict[str, str]] = None) -> MinioUploadConfig:
    source = load_env_files(env)

    upload = parse_endpoint(
        source.get("MINIO_ENDPOINT", ""),
        source.get("MINIO_PORT"),
        source.get("MINIO_USE_SSL"),
    )

    bucket_name = source.get("MINIO_BUCKET_NAME") or source.get("MINIO_BUCKET")
    access_key = source.get("MINIO_ACCESS_KEY")
    secret_key = source.get("MINIO_SECRET_KEY")

    missing = [
        name
        for name, value in {
            "MINIO_ACCESS_KEY": access_key,
            "MINIO_SECRET_KEY": secret_key,
            "MINIO_BUCKET_NAME": bucket_name,
        }.items()
        if not value
    ]
    if missing:
        raise ValueError(f"Missing required MinIO configuration: {', '.join(missing)}")

    public_endpoint = source.get("MINIO_PUBLIC_ENDPOINT") or ""
    public = None
    if public_endpoint.strip():
        public = parse_endpoint(public_endpoint, None, source.get("MINIO_PUBLIC_USE_SSL"))

    expires_raw = source.get("MINIO_PRESIGN_EXPIRES") or source.get("PPTX_PRESIGN_EXPIRES_SECONDS") or "604800"
    try:
        expires_seconds = int(expires_raw)
    except ValueError:
        expires_seconds = 604800
    expires_seconds = max(1, min(expires_seconds, 604800))

    return MinioUploadConfig(
        upload_endpoint=upload.endpoint,
        upload_secure=upload.secure,
        access_key=access_key,
        secret_key=secret_key,
        bucket_name=bucket_name,
        public_endpoint=public.endpoint if public else None,
        public_secure=public.secure if public else None,
        presign_expires_seconds=expires_seconds,
        object_prefix=(source.get("PPTX_OBJECT_PREFIX") or source.get("PPTX_MINIO_OBJECT_PREFIX") or "presentations").strip("/"),
        work_dir=source.get("PPTX_MINIO_WORK_DIR") or os.path.join(tempfile.gettempdir(), "pptx-minio-runs"),
        cleanup_local=parse_bool(source.get("PPTX_CLEANUP_LOCAL") or source.get("PPTX_MINIO_CLEANUP"), True),
    )


def sanitize_path_part(value: Optional[str], default: str) -> str:
    text = str(value or default).strip()
    text = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", text)
    text = re.sub(r"\s+", " ", text).strip(" .")
    return text or default


def ensure_pptx_filename(filename: Optional[str], title: Optional[str] = None) -> str:
    base = sanitize_path_part(filename or title or "deck", "deck")
    if not base.lower().endswith(".pptx"):
        base = f"{base}.pptx"
    return base


def build_object_key(
    user_id: Optional[str],
    filename: str,
    object_prefix: str,
    run_id: str,
    now: Optional[datetime] = None,
) -> str:
    current = now or datetime.now(timezone.utc)
    safe_user = sanitize_path_part(user_id, "anonymous")
    safe_file = ensure_pptx_filename(filename)
    return posixpath.join(
        object_prefix.strip("/") or "presentations",
        "users",
        safe_user,
        current.strftime("%Y"),
        current.strftime("%m"),
        current.strftime("%d"),
        sanitize_path_part(run_id, "run"),
        safe_file,
    )


def make_minio_client(config: MinioUploadConfig, public: bool = False):
    try:
        from minio import Minio
    except ImportError as exc:
        raise RuntimeError("Missing dependency: install the 'minio' Python package") from exc

    if public and config.public_endpoint:
        endpoint = config.public_endpoint
        secure = config.public_secure if config.public_secure is not None else config.upload_secure
    else:
        endpoint = config.upload_endpoint
        secure = config.upload_secure

    return Minio(
        endpoint,
        access_key=config.access_key,
        secret_key=config.secret_key,
        secure=secure,
    )


def upload_pptx_and_presign(file_path: str, object_key: str, config: MinioUploadConfig, download_filename: str) -> Dict:
    upload_client = make_minio_client(config, public=False)

    file_size = os.path.getsize(file_path)
    with open(file_path, "rb") as file_obj:
        upload_client.put_object(
            config.bucket_name,
            object_key,
            file_obj,
            length=file_size,
            content_type=PPTX_CONTENT_TYPE,
        )

    presign_client = make_minio_client(config, public=bool(config.public_endpoint))
    expires = timedelta(seconds=config.presign_expires_seconds)
    expires_at = datetime.now(timezone.utc) + expires
    encoded_filename = download_filename.replace('"', "")
    download_url = presign_client.presigned_get_object(
        config.bucket_name,
        object_key,
        expires=expires,
        response_headers={
            "response-content-type": PPTX_CONTENT_TYPE,
            "response-content-disposition": f'attachment; filename="{encoded_filename}"',
        },
    )

    return {
        "download_url": download_url,
        "object_key": object_key,
        "bucket": config.bucket_name,
        "expires_at": expires_at.isoformat().replace("+00:00", "Z"),
        "file_size": file_size,
        "mime_type": PPTX_CONTENT_TYPE,
    }
