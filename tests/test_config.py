"""Tests for platformdirs + pydantic-settings config resolution, Decimal precision, and CLI."""

from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

import pytest
from rich.console import Console

from branded_tracker import __version__
from branded_tracker.cli import main
from branded_tracker.config import (
    ConfigSource,
    get_user_config_file,
    get_user_data_dir,
    load_app_config,
    write_global_config,
)
from branded_tracker.models import AppConfig as ReexportedAppConfig
from branded_tracker.models import load_app_config as reexported_load_app_config


def test_package_version_and_models_reexport() -> None:
    assert __version__ == "0.3.0"
    assert ReexportedAppConfig.__name__ == "AppConfig"
    assert reexported_load_app_config is load_app_config


def test_four_level_precedence_and_relative_anchoring(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    cwd_dir = tmp_path / "workdir"
    cwd_dir.mkdir()
    monkeypatch.chdir(cwd_dir)

    user_data_dir = get_user_data_dir()
    user_cfg_file = get_user_config_file()

    # Level 4b: Defaults when no config.json exists anywhere -> anchored in user_data_dir
    cfg_defaults = load_app_config()
    assert cfg_defaults.config_source == ConfigSource.DEFAULTS
    assert cfg_defaults.config_path is None
    assert cfg_defaults.excel_path == user_data_dir / "Control_Ganancias_Branded_Surveys.xlsx"
    assert cfg_defaults.backup_dir == user_data_dir / ".backups"
    assert cfg_defaults.reports_dir == user_data_dir / "reports"
    assert cfg_defaults.sync_copy_path is None

    # Level 4a: Local ./config.json in cwd -> anchored in cwd_dir
    local_cfg = cwd_dir / "config.json"
    local_cfg.write_text(
        json.dumps({"excel_path": "Local.xlsx", "sync_copy_path": "local_sync"}),
        encoding="utf-8",
    )
    cfg_local = load_app_config()
    assert cfg_local.config_source == ConfigSource.LOCAL_FALLBACK
    assert cfg_local.config_path == local_cfg.resolve()
    assert cfg_local.excel_path == cwd_dir.resolve() / "Local.xlsx"
    assert cfg_local.backup_dir == cwd_dir.resolve() / ".backups"
    assert cfg_local.reports_dir == cwd_dir.resolve() / "reports"
    assert cfg_local.sync_copy_path == cwd_dir.resolve() / "local_sync"

    # Level 3: Global XDG config beats ./config.json, and relative paths anchor to user_data_dir
    user_cfg_file.parent.mkdir(parents=True, exist_ok=True)
    user_cfg_file.write_text(
        json.dumps(
            {
                "excel_path": "Global.xlsx",
                "backup_dir": "g_backups",
                "reports_dir": "g_reports",
                "sync_copy_path": "g_sync",
            }
        ),
        encoding="utf-8",
    )
    cfg_global = load_app_config()
    assert cfg_global.config_source == ConfigSource.USER_GLOBAL
    assert cfg_global.config_path == user_cfg_file.resolve()
    assert cfg_global.excel_path == user_data_dir / "Global.xlsx"
    assert cfg_global.backup_dir == user_data_dir / "g_backups"
    assert cfg_global.reports_dir == user_data_dir / "g_reports"
    assert cfg_global.sync_copy_path == user_data_dir / "g_sync"
    assert user_cfg_file.parent not in cfg_global.excel_path.parents

    # Level 2: BRANDED_TRACKER_CONFIG beats global XDG and anchors relative paths to its parent
    env_dir = tmp_path / "env_cfg_dir"
    env_dir.mkdir()
    env_cfg = env_dir / "custom_env.json"
    env_cfg.write_text(json.dumps({"excel_path": "Env.xlsx"}), encoding="utf-8")
    monkeypatch.setenv("BRANDED_TRACKER_CONFIG", str(env_cfg))

    cfg_env = load_app_config()
    assert cfg_env.config_source == ConfigSource.ENV_VAR
    assert cfg_env.config_path == env_cfg.resolve()
    assert cfg_env.excel_path == env_dir.resolve() / "Env.xlsx"
    assert cfg_env.backup_dir == env_dir.resolve() / ".backups"

    # Level 1: --config beats BRANDED_TRACKER_CONFIG and anchors relative paths to its parent
    cli_dir = tmp_path / "cli_cfg_dir"
    cli_dir.mkdir()
    cli_cfg = cli_dir / "cli.json"
    cli_cfg.write_text(json.dumps({"excel_path": "Cli.xlsx"}), encoding="utf-8")

    cfg_cli = load_app_config(cli_cfg)
    assert cfg_cli.config_source == ConfigSource.CLI_FLAG
    assert cfg_cli.config_path == cli_cfg.resolve()
    assert cfg_cli.excel_path == cli_dir.resolve() / "Cli.xlsx"


def test_level1_and_level2_errors_and_tilde_expansion(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    empty_cwd = tmp_path / "empty_cwd"
    empty_cwd.mkdir()
    monkeypatch.chdir(empty_cwd)

    fake_home = tmp_path / "fake_home"
    fake_home.mkdir()
    monkeypatch.setenv("HOME", str(fake_home))
    monkeypatch.setenv("USERPROFILE", str(fake_home))

    # Missing explicit --config raises FileNotFoundError without silent fallback
    with pytest.raises(FileNotFoundError, match="--config"):
        load_app_config(tmp_path / "missing.json")

    # Directory passed as --config raises ValueError
    cfg_dir = tmp_path / "dir_not_file"
    cfg_dir.mkdir()
    with pytest.raises(ValueError, match="archivo regular"):
        load_app_config(cfg_dir)

    # Missing BRANDED_TRACKER_CONFIG raises FileNotFoundError without silent fallback
    monkeypatch.setenv("BRANDED_TRACKER_CONFIG", str(tmp_path / "missing_env.json"))
    with pytest.raises(FileNotFoundError, match="BRANDED_TRACKER_CONFIG"):
        load_app_config()

    # Directory in BRANDED_TRACKER_CONFIG raises ValueError
    monkeypatch.setenv("BRANDED_TRACKER_CONFIG", str(cfg_dir))
    with pytest.raises(ValueError, match="archivo regular"):
        load_app_config()

    # Blank BRANDED_TRACKER_CONFIG is ignored cleanly -> falls back to DEFAULTS
    monkeypatch.setenv("BRANDED_TRACKER_CONFIG", "   ")
    assert load_app_config().config_source == ConfigSource.DEFAULTS

    # Tilde expansion works in BRANDED_TRACKER_CONFIG and in all 4 path fields
    home_cfg = fake_home / "tilde_cfg.json"
    home_cfg.write_text(
        json.dumps(
            {
                "excel_path": "~/books/Main.xlsx",
                "backup_dir": "~/books/.backups",
                "reports_dir": "~/books/reports",
                "sync_copy_path": "~/Drive/Main.xlsx",
            }
        ),
        encoding="utf-8",
    )
    monkeypatch.setenv("BRANDED_TRACKER_CONFIG", "~/tilde_cfg.json")
    cfg = load_app_config()
    assert cfg.config_source == ConfigSource.ENV_VAR
    assert cfg.config_path == home_cfg.resolve()
    assert cfg.excel_path == fake_home / "books" / "Main.xlsx"
    assert cfg.backup_dir == fake_home / "books" / ".backups"
    assert cfg.reports_dir == fake_home / "books" / "reports"
    assert cfg.sync_copy_path == fake_home / "Drive" / "Main.xlsx"


def test_env_var_overrides_and_strict_decimal_validation(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    cfg_file = tmp_path / "config.json"
    # Numeric JSON values (0.55, 100.00) must parse as exact Decimal without float drift
    cfg_file.write_text(
        '{"excel_path": "Json.xlsx", "default_commission_rate": 0.55, '
        '"alert_threshold_usd": 100.0}',
        encoding="utf-8",
    )
    cfg_json = load_app_config(cfg_file)
    assert isinstance(cfg_json.default_commission_rate, Decimal)
    assert cfg_json.default_commission_rate == Decimal("0.55")
    assert cfg_json.alert_threshold_usd == Decimal("100.00")
    assert cfg_json.env_overrides == ()

    # Override all 7 operational fields via BRANDED_TRACKER_* (with BRANDED_TRACKER_CONFIG)
    monkeypatch.setenv("BRANDED_TRACKER_CONFIG", str(cfg_file))
    monkeypatch.setenv("BRANDED_TRACKER_EXCEL_PATH", "EnvOverride.xlsx")
    monkeypatch.setenv("BRANDED_TRACKER_BACKUP_DIR", "env_bak")
    monkeypatch.setenv("BRANDED_TRACKER_REPORTS_DIR", "env_rep")
    monkeypatch.setenv("BRANDED_TRACKER_SYNC_COPY_PATH", str(tmp_path / "EnvSync"))
    monkeypatch.setenv("BRANDED_TRACKER_DEFAULT_COMMISSION_RATE", "0.60")
    monkeypatch.setenv("BRANDED_TRACKER_ALERT_THRESHOLD_USD", "150.5")
    monkeypatch.setenv("BRANDED_TRACKER_DEFAULT_EDITOR", "vim")

    cfg_overridden = load_app_config()
    assert cfg_overridden.excel_path == tmp_path.resolve() / "EnvOverride.xlsx"
    assert cfg_overridden.backup_dir == tmp_path.resolve() / "env_bak"
    assert cfg_overridden.reports_dir == tmp_path.resolve() / "env_rep"
    assert cfg_overridden.sync_copy_path == tmp_path / "EnvSync"
    assert cfg_overridden.default_commission_rate == Decimal("0.60")
    assert cfg_overridden.alert_threshold_usd == Decimal("150.50")
    assert cfg_overridden.default_editor == "vim"
    assert len(cfg_overridden.env_overrides) == 7

    # Invalid JSON root, out-of-range commission rate, bool values, and negative threshold fail
    bad_root = tmp_path / "bad_root.json"
    bad_root.write_text("[1, 2, 3]", encoding="utf-8")
    with pytest.raises(ValueError, match="objeto JSON"):
        load_app_config(bad_root)

    monkeypatch.setenv("BRANDED_TRACKER_DEFAULT_COMMISSION_RATE", "1.5")
    with pytest.raises(ValueError, match="fuera de rango"):
        load_app_config(cfg_file)
    monkeypatch.delenv("BRANDED_TRACKER_DEFAULT_COMMISSION_RATE")
    monkeypatch.delenv("BRANDED_TRACKER_ALERT_THRESHOLD_USD")

    bad_bool = tmp_path / "bad_bool.json"
    bad_bool.write_text(json.dumps({"default_commission_rate": True}), encoding="utf-8")
    with pytest.raises(ValueError, match="default_commission_rate"):
        load_app_config(bad_bool)

    bad_thresh = tmp_path / "bad_thresh.json"
    bad_thresh.write_text(json.dumps({"alert_threshold_usd": "0"}), encoding="utf-8")
    with pytest.raises(ValueError, match="mayor que cero"):
        load_app_config(bad_thresh)


def test_write_global_config_atomic_cleanup_on_failure(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def _boom_replace(_src: Path, _dst: Path) -> None:
        raise OSError("Simulated replace failure")

    monkeypatch.setattr("branded_tracker.config.os.replace", _boom_replace)
    with pytest.raises(OSError, match="Simulated replace failure"):
        write_global_config(excel_path="Control.xlsx")

    cfg_dir = get_user_config_file().parent
    leftover_tmps = list(cfg_dir.glob(".config_*.tmp"))
    assert leftover_tmps == []
    assert not get_user_config_file().exists()


def test_cli_config_show_init_overwrite_guard_and_errors(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    empty_cwd = tmp_path / "empty_cwd"
    empty_cwd.mkdir()
    monkeypatch.chdir(empty_cwd)

    # 1. Read-only 'branded config' defaults view
    c_default = Console(record=True, width=140)
    assert main(["config"], console=c_default) == 0
    out_default = c_default.export_text()
    assert "Valores por defecto" in out_default
    assert "Control_Ganancias_Branded_Surveys.xlsx" in out_default
    assert "None" not in out_default

    # 2. Invalid flag combinations return exit code 2
    c_bad1 = Console(record=True, width=120)
    assert main(["config", "--force"], console=c_bad1) == 2
    c_bad2 = Console(record=True, width=120)
    assert main(["config", "--init", "--config", str(tmp_path / "x.json")], console=c_bad2) == 2
    c_bad3 = Console(record=True, width=120)
    assert main(["config", "--init", "--excel-path", "   "], console=c_bad3) == 2

    # 3. 'branded config --init' creates global config with bracketed paths safely escaped
    sync_dir = tmp_path / "Google [Drive]"
    sync_dir.mkdir()
    c_init = Console(record=True, width=140)
    rc_init = main(
        [
            "config",
            "--init",
            "--excel-path",
            "MiControl.xlsx",
            "--sync-copy-path",
            str(sync_dir),
        ],
        console=c_init,
    )
    assert rc_init == 0
    user_cfg = get_user_config_file()
    assert user_cfg.is_file()
    saved_payload = json.loads(user_cfg.read_text(encoding="utf-8"))
    assert saved_payload["excel_path"] == "MiControl.xlsx"
    assert saved_payload["sync_copy_path"] == str(sync_dir)
    assert saved_payload["default_commission_rate"] == "0.55"
    assert saved_payload["alert_threshold_usd"] == "100.00"
    out_init = c_init.export_text()
    assert str(get_user_data_dir() / "MiControl.xlsx") in out_init
    assert f"{sync_dir}" in out_init

    # 4. Read-only 'branded config' now reports USER_GLOBAL and disk status
    c_show = Console(record=True, width=200)
    assert main(["config"], console=c_show) == 0
    out_show = c_show.export_text()
    assert "Configuración global de usuario" in out_show
    assert f"{sync_dir}" in out_show
    assert "Existe (directorio)" in out_show

    # 5. Overwrite guard: Enter (default No) preserves existing global config
    c_abort = Console(record=True, width=120)
    rc_abort = main(
        ["config", "--init", "--excel-path", "Otro.xlsx"],
        console=c_abort,
        prompt_fn=lambda _p: "",
    )
    assert rc_abort == 0
    assert "no fue modificada" in c_abort.export_text()
    assert json.loads(user_cfg.read_text(encoding="utf-8"))["excel_path"] == "MiControl.xlsx"

    # 6. Overwrite guard: 's' overwrites global config
    c_yes = Console(record=True, width=120)
    rc_yes = main(
        ["config", "--init", "--excel-path", "Nuevo.xlsx"],
        console=c_yes,
        prompt_fn=lambda _p: "s",
    )
    assert rc_yes == 0
    assert json.loads(user_cfg.read_text(encoding="utf-8"))["excel_path"] == "Nuevo.xlsx"

    # 7. Corrupted global config can be repaired with 'branded config --init --force'
    user_cfg.write_text("{corrupt json", encoding="utf-8")
    c_broken = Console(record=True, width=120)
    assert main(["config"], console=c_broken) == 1
    assert "Error de configuración" in c_broken.export_text()

    # Without TTY / EOF on existing config returns 1 and suggests --force
    c_eof = Console(record=True, width=120)
    monkeypatch.setattr("sys.stdin.isatty", lambda: False)
    assert (
        main(
            ["config", "--init"],
            console=c_eof,
            prompt_fn=lambda _p: (_ for _ in ()).throw(EOFError()),
        )
        == 1
    )
    assert "--force" in c_eof.export_text()

    # --force repairs corrupted global config without prompting
    monkeypatch.setenv("BRANDED_TRACKER_CONFIG", str(tmp_path / "env_override.json"))
    (tmp_path / "env_override.json").write_text("{}", encoding="utf-8")
    c_force = Console(record=True, width=140)
    rc_force = main(
        ["config", "--init", "--force", "--excel-path", "Reparado.xlsx"],
        console=c_force,
    )
    assert rc_force == 0
    assert json.loads(user_cfg.read_text(encoding="utf-8"))["excel_path"] == "Reparado.xlsx"
    assert "Aviso de Precedencia Activa" in c_force.export_text()


def test_cli_estado_active_workbook_footer_and_bracket_escaping(
    legacy_workbook_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    # 1. Local fallback in cwd omits '(origen: ...)' and prints escaped path
    local_dir = tmp_path / "Proyecto [Local]"
    local_dir.mkdir()
    monkeypatch.chdir(local_dir)
    local_xlsx = local_dir / "Local.xlsx"
    (local_dir / "config.json").write_text(
        json.dumps({"excel_path": "Local.xlsx"}),
        encoding="utf-8",
    )

    c_local = Console(record=True, width=160)
    assert main(["estado"], console=c_local) == 0
    out_local = " ".join(c_local.export_text().split())
    assert f"Libro activo: {local_xlsx.resolve()}" in out_local
    assert "(origen:" not in out_local
    assert "None" not in out_local

    # 2. Explicit --config with existing workbook in bracketed dir shows '(origen: --config)'
    bracket_dir = tmp_path / "Datos [2026]"
    bracket_dir.mkdir()
    target_xlsx = bracket_dir / legacy_workbook_path.name
    target_xlsx.write_bytes(legacy_workbook_path.read_bytes())
    cfg_file = bracket_dir / "config.json"
    cfg_file.write_text(
        json.dumps({"excel_path": str(target_xlsx)}),
        encoding="utf-8",
    )

    c_flag = Console(record=True, width=180)
    assert main(["estado", "--config", str(cfg_file)], console=c_flag) == 0
    out_flag = " ".join(c_flag.export_text().split())
    assert f"Libro activo: {target_xlsx} (origen: --config)" in out_flag
    assert "None" not in out_flag

    # 3. Root-level --config and -c work identically, while conflicting dual --config exits 2
    c_root = Console(record=True, width=180)
    assert main(["--config", str(cfg_file), "estado"], console=c_root) == 0
    assert f"Libro activo: {target_xlsx} (origen: --config)" in " ".join(
        c_root.export_text().split()
    )

    c_short = Console(record=True, width=180)
    assert main(["-c", str(cfg_file), "estado"], console=c_short) == 0
    assert f"Libro activo: {target_xlsx} (origen: --config)" in " ".join(
        c_short.export_text().split()
    )

    other_cfg = bracket_dir / "other.json"
    other_cfg.write_text("{}", encoding="utf-8")
    c_conflict = Console(record=True, width=180)
    assert (
        main(
            ["--config", str(cfg_file), "estado", "--config", str(other_cfg)],
            console=c_conflict,
        )
        == 2
    )
    assert "valores distintos para --config" in c_conflict.export_text()
