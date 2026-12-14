"""Global XDG/platformdirs configuration and pydantic-settings validation for branded-tracker."""

from __future__ import annotations

import json
import os
import tempfile
from contextvars import ContextVar
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from enum import StrEnum
from pathlib import Path
from typing import Any

from platformdirs import user_config_path, user_data_path
from pydantic import field_validator
from pydantic.fields import FieldInfo
from pydantic_settings import BaseSettings, PydanticBaseSettingsSource, SettingsConfigDict

APP_NAME = "branded-tracker"
DEFAULT_CONFIG_FILENAME = "config.json"
ENV_CONFIG_PATH_VAR = "BRANDED_TRACKER_CONFIG"
ENV_PREFIX = "BRANDED_TRACKER_"

DEFAULT_NEW_CUT_RATE = Decimal("0.55")
DEFAULT_ALERT_THRESHOLD_USD = Decimal("100.00")
DEFAULT_EDITOR = "nano"
DEFAULT_EXCEL_FILENAME = "Control_Ganancias_Branded_Surveys.xlsx"
DEFAULT_BACKUP_DIRNAME = ".backups"
DEFAULT_REPORTS_DIRNAME = "reports"

_TWO_PLACES = Decimal("0.01")

OPERATIONAL_ENV_VARS: tuple[str, ...] = (
    "BRANDED_TRACKER_EXCEL_PATH",
    "BRANDED_TRACKER_BACKUP_DIR",
    "BRANDED_TRACKER_REPORTS_DIR",
    "BRANDED_TRACKER_SYNC_COPY_PATH",
    "BRANDED_TRACKER_DEFAULT_COMMISSION_RATE",
    "BRANDED_TRACKER_ALERT_THRESHOLD_USD",
    "BRANDED_TRACKER_DEFAULT_EDITOR",
)

_ACTIVE_JSON_CONFIG_PATH: ContextVar[Path | None] = ContextVar(
    "_ACTIVE_JSON_CONFIG_PATH",
    default=None,
)


class ConfigSource(StrEnum):
    """Origin from which the active configuration was resolved."""

    CLI_FLAG = "cli_flag"
    ENV_VAR = "env_var"
    USER_GLOBAL = "user_global"
    LOCAL_FALLBACK = "local_fallback"
    DEFAULTS = "defaults"


def get_user_config_dir() -> Path:
    """Return the OS-appropriate user configuration directory via platformdirs."""
    return user_config_path(APP_NAME, appauthor=False)


def get_user_data_dir() -> Path:
    """Return the OS-appropriate user data directory via platformdirs."""
    return user_data_path(APP_NAME, appauthor=False)


def get_user_config_file() -> Path:
    """Return the global user config.json path inside user_config_dir."""
    return get_user_config_dir() / DEFAULT_CONFIG_FILENAME


@dataclass(frozen=True, slots=True)
class AppConfig:
    """Resolved immutable application configuration with path and source traceability."""

    excel_path: Path
    backup_dir: Path
    default_commission_rate: Decimal = DEFAULT_NEW_CUT_RATE
    alert_threshold_usd: Decimal = DEFAULT_ALERT_THRESHOLD_USD
    default_editor: str = DEFAULT_EDITOR
    reports_dir: Path = Path(DEFAULT_REPORTS_DIRNAME)
    sync_copy_path: Path | None = None
    config_source: ConfigSource = ConfigSource.DEFAULTS
    config_path: Path | None = None
    env_overrides: tuple[str, ...] = ()


def _parse_config_decimal(value: object, field_name: str) -> Decimal:
    """Parse str, int, or Decimal strictly rejecting bool and native float."""
    if isinstance(value, (bool, float)) or not isinstance(value, (str, int, Decimal)):
        msg = f"{field_name} inválido en config.json."
        raise ValueError(msg)
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    cleaned = value.strip().replace(",", "").replace("$", "").strip()
    if not cleaned:
        msg = f"{field_name} inválido: valor numérico vacío."
        raise ValueError(msg)
    try:
        return Decimal(cleaned)
    except InvalidOperation as exc:
        msg = f"{field_name} inválido en config.json: {value!r}"
        raise ValueError(msg) from exc


class _DecimalJsonConfigSettingsSource(PydanticBaseSettingsSource):
    """JSON settings source that parses floating literals directly into Decimal."""

    def __init__(self, settings_cls: type[BaseSettings], json_file: Path | None) -> None:
        super().__init__(settings_cls)
        self._json_file = json_file
        self._data: dict[str, Any] = self._load_json()

    def _load_json(self) -> dict[str, Any]:
        if self._json_file is None:
            return {}
        raw_content = self._json_file.read_text(encoding="utf-8")
        loaded: object = json.loads(raw_content, parse_float=Decimal, parse_int=int)
        if not isinstance(loaded, dict):
            msg = f"El archivo {self._json_file} debe contener un objeto JSON."
            raise ValueError(msg)
        return {str(key): val for key, val in loaded.items()}

    def get_field_value(self, field: FieldInfo, field_name: str) -> tuple[Any, str, bool]:
        value = self._data.get(field_name)
        return value, field_name, False

    def __call__(self) -> dict[str, Any]:
        return dict(self._data)


class BrandedSettings(BaseSettings):
    """Validated settings supporting BRANDED_TRACKER_* env overrides and Decimal JSON."""

    model_config = SettingsConfigDict(
        env_prefix=ENV_PREFIX,
        extra="ignore",
        case_sensitive=False,
    )

    excel_path: str = DEFAULT_EXCEL_FILENAME
    backup_dir: str = DEFAULT_BACKUP_DIRNAME
    reports_dir: str = DEFAULT_REPORTS_DIRNAME
    default_commission_rate: Decimal = DEFAULT_NEW_CUT_RATE
    alert_threshold_usd: Decimal = DEFAULT_ALERT_THRESHOLD_USD
    default_editor: str = DEFAULT_EDITOR
    sync_copy_path: str | None = None

    @classmethod
    def settings_customise_sources(
        cls,
        settings_cls: type[BaseSettings],
        init_settings: PydanticBaseSettingsSource,
        env_settings: PydanticBaseSettingsSource,
        dotenv_settings: PydanticBaseSettingsSource,
        file_secret_settings: PydanticBaseSettingsSource,
    ) -> tuple[PydanticBaseSettingsSource, ...]:
        del dotenv_settings
        json_source = _DecimalJsonConfigSettingsSource(
            settings_cls,
            _ACTIVE_JSON_CONFIG_PATH.get(),
        )
        return (
            init_settings,
            env_settings,
            json_source,
            file_secret_settings,
        )

    @field_validator("excel_path", mode="before")
    @classmethod
    def _validate_excel_path(cls, value: object) -> str:
        return _clean_nonempty_str(value, DEFAULT_EXCEL_FILENAME, "excel_path")

    @field_validator("backup_dir", mode="before")
    @classmethod
    def _validate_backup_dir(cls, value: object) -> str:
        return _clean_nonempty_str(value, DEFAULT_BACKUP_DIRNAME, "backup_dir")

    @field_validator("reports_dir", mode="before")
    @classmethod
    def _validate_reports_dir(cls, value: object) -> str:
        return _clean_nonempty_str(value, DEFAULT_REPORTS_DIRNAME, "reports_dir")

    @field_validator("default_editor", mode="before")
    @classmethod
    def _validate_default_editor(cls, value: object) -> str:
        return _clean_nonempty_str(value, DEFAULT_EDITOR, "default_editor")

    @field_validator("sync_copy_path", mode="before")
    @classmethod
    def _validate_sync_copy_path(cls, value: object) -> str | None:
        if value is None:
            return None
        if not isinstance(value, str):
            msg = "sync_copy_path inválido en config.json: debe ser una ruta de texto o null."
            raise ValueError(msg)
        cleaned = value.strip()
        return cleaned or None

    @field_validator("default_commission_rate", mode="before")
    @classmethod
    def _validate_commission_rate(cls, value: object) -> Decimal:
        rate = _parse_config_decimal(value, "default_commission_rate")
        if rate <= Decimal("0") or rate > Decimal("1"):
            msg = f"default_commission_rate fuera de rango (0, 1]: {rate}"
            raise ValueError(msg)
        return rate

    @field_validator("alert_threshold_usd", mode="before")
    @classmethod
    def _validate_alert_threshold(cls, value: object) -> Decimal:
        threshold = _parse_config_decimal(value, "alert_threshold_usd").quantize(
            _TWO_PLACES,
            rounding=ROUND_HALF_UP,
        )
        if threshold <= Decimal("0"):
            msg = f"alert_threshold_usd debe ser mayor que cero: {threshold}"
            raise ValueError(msg)
        return threshold


def _clean_nonempty_str(value: object, default: str, field_name: str) -> str:
    if value is None:
        return default
    if not isinstance(value, str):
        msg = f"{field_name} inválido en config.json: debe ser texto."
        raise ValueError(msg)
    cleaned = value.strip()
    return cleaned or default


def _validate_regular_config_file(raw_path: Path, label: str) -> Path:
    expanded = raw_path.expanduser()
    if not expanded.exists():
        msg = f"Archivo de configuración no encontrado ({label}): {raw_path}"
        raise FileNotFoundError(msg)
    if not expanded.is_file():
        msg = f"La ruta de configuración no es un archivo regular ({label}): {raw_path}"
        raise ValueError(msg)
    return expanded.resolve()


def _resolve_config_source(config_path: Path | None) -> tuple[ConfigSource, Path | None]:
    """Resolve the active config.json source using 4-level precedence."""
    if config_path is not None:
        resolved = _validate_regular_config_file(config_path, "--config")
        return ConfigSource.CLI_FLAG, resolved

    env_cfg_raw = os.environ.get(ENV_CONFIG_PATH_VAR, "").strip()
    if env_cfg_raw:
        resolved = _validate_regular_config_file(Path(env_cfg_raw), ENV_CONFIG_PATH_VAR)
        return ConfigSource.ENV_VAR, resolved

    global_cfg = get_user_config_file()
    if global_cfg.exists():
        if not global_cfg.is_file():
            msg = f"La configuración global existe pero no es un archivo regular: {global_cfg}"
            raise ValueError(msg)
        return ConfigSource.USER_GLOBAL, global_cfg.resolve()

    local_cfg = Path.cwd() / DEFAULT_CONFIG_FILENAME
    if local_cfg.exists():
        if not local_cfg.is_file():
            msg = f"El archivo local {local_cfg} existe pero no es un archivo regular."
            raise ValueError(msg)
        return ConfigSource.LOCAL_FALLBACK, local_cfg.resolve()

    return ConfigSource.DEFAULTS, None


def _resolve_relative_anchor(source: ConfigSource, active_config_path: Path | None) -> Path:
    """Return anchor directory for relative paths (config parent vs user_data_dir)."""
    if source in (ConfigSource.CLI_FLAG, ConfigSource.ENV_VAR, ConfigSource.LOCAL_FALLBACK):
        if active_config_path is None:
            msg = f"Origen {source.value} requiere una ruta de config.json."
            raise ValueError(msg)
        return active_config_path.resolve().parent
    return get_user_data_dir()


def _resolve_configured_path(raw: str, base_dir: Path) -> Path:
    candidate = Path(raw).expanduser()
    if candidate.is_absolute():
        return candidate
    return base_dir / candidate


def _detect_active_env_overrides() -> tuple[str, ...]:
    upper_env = {key.upper() for key in os.environ}
    return tuple(var for var in OPERATIONAL_ENV_VARS if var in upper_env)


def load_app_config_for_source(
    source: ConfigSource,
    active_config_path: Path | None,
) -> AppConfig:
    """Load and validate AppConfig from an already-resolved ConfigSource and JSON path."""
    token = _ACTIVE_JSON_CONFIG_PATH.set(active_config_path)
    try:
        settings = BrandedSettings()
    finally:
        _ACTIVE_JSON_CONFIG_PATH.reset(token)

    base_dir = _resolve_relative_anchor(source, active_config_path)
    excel_p = _resolve_configured_path(settings.excel_path, base_dir)
    backup_p = _resolve_configured_path(settings.backup_dir, base_dir)
    reports_p = _resolve_configured_path(settings.reports_dir, base_dir)
    sync_p = (
        _resolve_configured_path(settings.sync_copy_path, base_dir)
        if settings.sync_copy_path is not None
        else None
    )

    return AppConfig(
        excel_path=excel_p,
        backup_dir=backup_p,
        default_commission_rate=settings.default_commission_rate,
        alert_threshold_usd=settings.alert_threshold_usd,
        default_editor=settings.default_editor,
        reports_dir=reports_p,
        sync_copy_path=sync_p,
        config_source=source,
        config_path=active_config_path,
        env_overrides=_detect_active_env_overrides(),
    )


def load_app_config(config_path: Path | None = None) -> AppConfig:
    """Load AppConfig using 4-level precedence, env overrides, and strict Decimal parsing."""
    source, active_path = _resolve_config_source(config_path)
    return load_app_config_for_source(source, active_path)


def write_global_config(
    *,
    excel_path: str | None = None,
    sync_copy_path: str | None = None,
    backup_dir: str = DEFAULT_BACKUP_DIRNAME,
    reports_dir: str = DEFAULT_REPORTS_DIRNAME,
    default_commission_rate: Decimal = DEFAULT_NEW_CUT_RATE,
    alert_threshold_usd: Decimal = DEFAULT_ALERT_THRESHOLD_USD,
    default_editor: str = DEFAULT_EDITOR,
) -> Path:
    """Atomically write the global user config.json inside user_config_dir."""
    target = get_user_config_file()
    target.parent.mkdir(parents=True, exist_ok=True)

    cleaned_excel = excel_path.strip() if excel_path is not None else ""
    effective_excel = cleaned_excel or DEFAULT_EXCEL_FILENAME

    cleaned_sync = sync_copy_path.strip() if sync_copy_path is not None else ""
    effective_sync: str | None = cleaned_sync or None

    payload: dict[str, str | None] = {
        "excel_path": effective_excel,
        "backup_dir": backup_dir.strip() or DEFAULT_BACKUP_DIRNAME,
        "reports_dir": reports_dir.strip() or DEFAULT_REPORTS_DIRNAME,
        "default_commission_rate": str(default_commission_rate),
        "alert_threshold_usd": str(
            alert_threshold_usd.quantize(_TWO_PLACES, rounding=ROUND_HALF_UP)
        ),
        "default_editor": default_editor.strip() or DEFAULT_EDITOR,
        "sync_copy_path": effective_sync,
    }
    serialized = json.dumps(payload, indent=2, ensure_ascii=False) + "\n"

    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            dir=target.parent,
            prefix=".config_",
            suffix=".tmp",
            encoding="utf-8",
            delete=False,
        ) as tmp_file:
            tmp_path = Path(tmp_file.name)
            tmp_file.write(serialized)
            tmp_file.flush()
            os.fsync(tmp_file.fileno())
        os.replace(tmp_path, target)
    except BaseException:
        if tmp_path is not None:
            tmp_path.unlink(missing_ok=True)
        raise

    return target
