"""Configuration loader, path helpers, hashing, and strict secret redaction for Data Analytics Studio."""

from __future__ import annotations

import hashlib
import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

REDACTED_PLACEHOLDER = "***REDACTED***"
CHUNK_SIZE = 1024 * 1024
_MEMORY_LIMIT_RE = re.compile(
    r"^\s*\d+(?:\.\d+)?\s*(?:B|KB|MB|GB|TB|KIB|MIB|GIB|TIB|K|M|G|T)\s*$",
    re.IGNORECASE,
)


class DataAnalyticsError(RuntimeError):
    """Domain error raised by Data Analytics Studio operations."""


def _clean_env_val(raw: Optional[str]) -> Optional[str]:
    if raw is None:
        return None
    s = raw.strip()
    if not s or (s.startswith("{{") and s.endswith("}}")):
        return None
    return s


def _parse_bool(value: Any, default: bool = False) -> bool:
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    cleaned = _clean_env_val(str(value))
    if cleaned is None:
        return default
    low = cleaned.lower()
    if low in ("1", "true", "yes", "on"):
        return True
    if low in ("0", "false", "no", "off"):
        return False
    return default


def _parse_int(value: Any, default: int, min_val: int, max_val: int) -> int:
    if value is None:
        return default
    cleaned = _clean_env_val(str(value))
    if cleaned is None:
        return default
    try:
        parsed = int(float(cleaned))
    except (TypeError, ValueError):
        return default
    return max(min_val, min(max_val, parsed))


def _default_output_dir() -> Path:
    return Path.home() / "data-analytics-outputs"


def redact_text(text: str, secrets: Sequence[str]) -> str:
    """Replace any configured secret string inside text with a redaction marker."""
    if not text or not secrets:
        return text
    result = text
    unique_secrets = sorted(
        {s for s in secrets if isinstance(s, str) and len(s) >= 3},
        key=len,
        reverse=True,
    )
    for secret in unique_secrets:
        if secret in result:
            result = result.replace(secret, REDACTED_PLACEHOLDER)
    return result


def redact_value(obj: Any, secrets: Sequence[str]) -> Any:
    """Recursively redact any secret values found in strings within dicts/lists."""
    if not secrets:
        return obj
    if isinstance(obj, str):
        return redact_text(obj, secrets)
    if isinstance(obj, list):
        return [redact_value(item, secrets) for item in obj]
    if isinstance(obj, tuple):
        return [redact_value(item, secrets) for item in obj]
    if isinstance(obj, dict):
        return {k: redact_value(v, secrets) for k, v in obj.items()}
    return obj


def _extract_auth_header_secrets(raw: Optional[str]) -> List[str]:
    if not raw:
        return []
    out: List[str] = [raw]
    text = raw.strip()
    if ":" in text:
        _, val = text.split(":", 1)
        val = val.strip()
        if len(val) >= 3:
            out.append(val)
        parts = val.split()
        if len(parts) >= 2 and len(parts[-1]) >= 3:
            out.append(parts[-1])
    else:
        parts = text.split()
        if len(parts) >= 2 and len(parts[-1]) >= 3:
            out.append(parts[-1])
    return out


def parse_http_auth_header(raw: Optional[str]) -> Optional[Tuple[str, str]]:
    """Parse optional httpAuthHeader into a (header_name, header_value) tuple."""
    if not raw or not raw.strip():
        return None
    text = raw.strip()
    if ":" in text:
        name, val = text.split(":", 1)
        name_clean = name.strip()
        val_clean = val.strip()
        if name_clean and val_clean and " " not in name_clean:
            return name_clean, val_clean
    return "Authorization", text


@dataclass
class DataAnalyticsConfig:
    """Runtime configuration for Data Analytics Studio."""

    output_dir: Path = field(default_factory=_default_output_dir)
    memory_limit: str = "2GB"
    threads: int = 2
    default_max_rows: int = 200
    chart_dpi: int = 200
    s3_access_key_id: Optional[str] = None
    s3_secret_access_key: Optional[str] = None
    http_auth_header: Optional[str] = None
    allow_private_urls: bool = False

    def validate(self) -> "DataAnalyticsConfig":
        mem = (self.memory_limit or "2GB").strip()
        if not _MEMORY_LIMIT_RE.match(mem):
            raise ValueError(
                f"Invalid `memory_limit` {mem!r}. Expected DuckDB size like '512MB', '2GB', or '4GiB'."
            )
        self.memory_limit = re.sub(r"\s+", "", mem).upper()
        self.threads = max(1, min(64, int(self.threads)))
        self.default_max_rows = max(1, min(10000, int(self.default_max_rows)))
        self.chart_dpi = max(72, min(600, int(self.chart_dpi)))
        self.output_dir = Path(os.path.expanduser(str(self.output_dir))).resolve()
        return self

    def secret_values(self) -> List[str]:
        values: List[str] = []
        if self.s3_access_key_id:
            values.append(self.s3_access_key_id)
        if self.s3_secret_access_key:
            values.append(self.s3_secret_access_key)
        if self.http_auth_header:
            values.extend(_extract_auth_header_secrets(self.http_auth_header))
        return values

    def redact_text(self, text: str) -> str:
        return redact_text(text, self.secret_values())

    def redact_data(self, data: Any) -> Any:
        return redact_value(data, self.secret_values())

    def to_safe_dict(self) -> Dict[str, Any]:
        """Return a JSON-serializable view of configuration with all secrets omitted."""
        return {
            "output_dir": str(self.output_dir),
            "memory_limit": self.memory_limit,
            "threads": self.threads,
            "default_max_rows": self.default_max_rows,
            "chart_dpi": self.chart_dpi,
            "s3_access_key_id_configured": bool(self.s3_access_key_id),
            "s3_secret_access_key_configured": bool(self.s3_secret_access_key),
            "s3_credentials_configured": bool(self.s3_access_key_id and self.s3_secret_access_key),
            "http_auth_header_configured": bool(self.http_auth_header),
            "allow_private_urls": self.allow_private_urls,
        }


def load_config(config_path: Optional[str] = None) -> DataAnalyticsConfig:
    """Load configuration from optional JSON file plus environment overrides."""
    cfg = DataAnalyticsConfig()

    chosen_file: Optional[Path] = None
    explicit_cfg = _clean_env_val(config_path)
    if explicit_cfg:
        chosen_file = Path(os.path.expanduser(explicit_cfg)).resolve()
        if not chosen_file.is_file():
            raise FileNotFoundError(f"Config file not found: {chosen_file}")
    else:
        env_cfg = _clean_env_val(os.environ.get("DATA_ANALYTICS_CONFIG"))
        if env_cfg:
            chosen_file = Path(os.path.expanduser(env_cfg)).resolve()
            if not chosen_file.is_file():
                raise FileNotFoundError(f"Config file not found: {chosen_file}")
        else:
            user_cfg = Path.home() / ".data-analytics-studio" / "config.json"
            if user_cfg.is_file():
                chosen_file = user_cfg

    if chosen_file:
        data = json.loads(chosen_file.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            raise ValueError(f"Config file must be a JSON object: {chosen_file}")

        def _get(*keys: str) -> Any:
            for key in keys:
                if key in data and data[key] is not None:
                    return data[key]
            return None

        val = _get("output_dir", "outputDir")
        if val is not None:
            cleaned = _clean_env_val(str(val))
            if cleaned:
                cfg.output_dir = Path(os.path.expanduser(cleaned))
        val = _get("memory_limit", "memoryLimit")
        if val is not None:
            cleaned = _clean_env_val(str(val))
            if cleaned:
                cfg.memory_limit = cleaned
        val = _get("threads")
        if val is not None:
            cfg.threads = _parse_int(val, cfg.threads, 1, 64)
        val = _get("default_max_rows", "defaultMaxRows")
        if val is not None:
            cfg.default_max_rows = _parse_int(val, cfg.default_max_rows, 1, 10000)
        val = _get("chart_dpi", "chartDpi")
        if val is not None:
            cfg.chart_dpi = _parse_int(val, cfg.chart_dpi, 72, 600)
        val = _get("s3_access_key_id", "s3AccessKeyId")
        if val is not None:
            cfg.s3_access_key_id = _clean_env_val(str(val))
        val = _get("s3_secret_access_key", "s3SecretAccessKey")
        if val is not None:
            cfg.s3_secret_access_key = _clean_env_val(str(val))
        val = _get("http_auth_header", "httpAuthHeader")
        if val is not None:
            cfg.http_auth_header = _clean_env_val(str(val))
        val = _get("allow_private_urls", "allowPrivateUrls")
        if val is not None:
            cfg.allow_private_urls = _parse_bool(val, cfg.allow_private_urls)

    def _env(*names: str) -> Optional[str]:
        for name in names:
            v = _clean_env_val(os.environ.get(name))
            if v is not None:
                return v
        return None

    if (v := _env("DATA_ANALYTICS_OUTPUT_DIR")) is not None:
        cfg.output_dir = Path(os.path.expanduser(v))
    if (v := _env("DATA_ANALYTICS_MEMORY_LIMIT")) is not None:
        cfg.memory_limit = v
    if (v := _env("DATA_ANALYTICS_THREADS")) is not None:
        cfg.threads = _parse_int(v, cfg.threads, 1, 64)
    if (v := _env("DATA_ANALYTICS_DEFAULT_MAX_ROWS")) is not None:
        cfg.default_max_rows = _parse_int(v, cfg.default_max_rows, 1, 10000)
    if (v := _env("DATA_ANALYTICS_CHART_DPI")) is not None:
        cfg.chart_dpi = _parse_int(v, cfg.chart_dpi, 72, 600)
    if (v := _env("DATA_ANALYTICS_S3_ACCESS_KEY_ID", "AWS_ACCESS_KEY_ID")) is not None:
        cfg.s3_access_key_id = v
    if (v := _env("DATA_ANALYTICS_S3_SECRET_ACCESS_KEY", "AWS_SECRET_ACCESS_KEY")) is not None:
        cfg.s3_secret_access_key = v
    if (v := _env("DATA_ANALYTICS_HTTP_AUTH_HEADER")) is not None:
        cfg.http_auth_header = v
    if (v := _env("DATA_ANALYTICS_ALLOW_PRIVATE_URLS")) is not None:
        cfg.allow_private_urls = _parse_bool(v, cfg.allow_private_urls)

    return cfg.validate()


def sanitize_filename(name: str, fallback: str = "output.dat") -> str:
    """Return a safe basename without directory traversal or illegal path characters."""
    raw = (name or "").replace("\\", "/").strip()
    base = Path(raw).name if raw else ""
    base = re.sub(r"[\x00-\x1f<>:\"/\\|?*]+", "_", base).strip(" .")
    if not base or base in (".", ".."):
        return fallback
    return base


def resolve_dir(default_dir: Path, override: Optional[str] = None) -> Path:
    """Resolve and create a target output directory."""
    if override and str(override).strip():
        target = Path(os.path.expanduser(str(override).strip())).resolve()
    else:
        target = Path(os.path.expanduser(str(default_dir))).resolve()
    target.mkdir(parents=True, exist_ok=True)
    return target


def resolve_output_path(
    default_dir: Path,
    default_name: str,
    expected_ext: str,
    output_dir: Optional[str] = None,
    output_name: Optional[str] = None,
) -> Path:
    """Resolve a safe output file path ensuring the expected extension and no directory traversal."""
    target_dir = resolve_dir(default_dir, output_dir)
    ext = expected_ext if expected_ext.startswith(".") else f".{expected_ext}"
    raw_name = sanitize_filename(output_name or default_name, fallback=default_name)
    if not raw_name.lower().endswith(ext.lower()):
        raw_name = f"{raw_name}{ext}"
    final_path = (target_dir / raw_name).resolve()
    if not final_path.is_relative_to(target_dir.resolve()):
        raise ValueError("Output filename escapes target directory.")
    return final_path


def compute_file_sha256(path: Path) -> Tuple[str, int]:
    """Stream-compute SHA-256 hex digest and byte size of a file."""
    h = hashlib.sha256()
    total = 0
    with path.open("rb") as fh:
        while True:
            chunk = fh.read(CHUNK_SIZE)
            if not chunk:
                break
            h.update(chunk)
            total += len(chunk)
    return h.hexdigest(), total
