"""End-to-end integration tests for CLI commands (cargar, corte, estado, auditar)."""

from __future__ import annotations

import json
import sys
from collections.abc import Iterator
from pathlib import Path

import pytest
from rich.console import Console

from branded_tracker.cli import main


def _write_test_config(tmp_path: Path, xlsx_path: Path, editor: str = "nano") -> Path:
    cfg = tmp_path / "config.json"
    cfg.write_text(
        json.dumps(
            {
                "excel_path": str(xlsx_path),
                "backup_dir": str(tmp_path / ".backups"),
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": editor,
            }
        ),
        encoding="utf-8",
    )
    return cfg


def _make_prompt_feeder(answers: list[str]) -> Iterator[str]:
    return iter(answers)


def test_full_cli_lifecycle_migration_50_to_55_and_alerts(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    cfg_path = _write_test_config(tmp_path, legacy_workbook_path)
    console = Console(record=True, width=120)

    # 1. Read-only estado on legacy workbook
    rc_estado = main(["estado", "--config", str(cfg_path)], console=console)
    assert rc_estado == 0
    out_estado = console.export_text()
    assert "Corte 2 (Pendiente)" in out_estado
    assert "50%" in out_estado
    assert "1,532 pts" in out_estado

    # 2. Read-only auditar matching exact 1,532 theoretical balance
    rc_audit_pre = main(
        ["auditar", "--saldo-actual", "1532", "--config", str(cfg_path)],
        console=console,
    )
    assert rc_audit_pre == 0

    # 3. Close Corte 2 paying custom $25.00 (exact $24.15 -> $0.85 motivational bonus)
    corte_answers = _make_prompt_feeder(["25.00", "s"])
    rc_corte = main(
        ["corte", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(corte_answers),
    )
    assert rc_corte == 0
    out_corte = console.export_text()
    assert "Corte 3 (Pendiente)" in out_corte
    assert "55%" in out_corte

    # 4. Guard check: running 'branded corte' on empty Corte 3 (0 rows) aborts cleanly
    backups_before = list((tmp_path / ".backups").glob("*.xlsx"))
    rc_empty_corte = main(["corte", "--config", str(cfg_path)], console=console)
    assert rc_empty_corte == 1
    backups_after = list((tmp_path / ".backups").glob("*.xlsx"))
    assert len(backups_after) == len(backups_before)
    assert "0 transacciones" in console.export_text()

    # 5. Load into Corte 3 triggering SECONDARY notice (9,500 worker + 700 bonus = 10,200)
    batch1_file = tmp_path / "batch1.txt"
    batch1_file.write_text(
        "Survey\tSurvey Completion - Survey for you!\t9500 Points\tDec 5\n"
        "Elite Survey Bonus\tGold Badge - Weekly\t700 Points\tDec 5\n",
        encoding="utf-8",
    )
    ans_b1 = _make_prompt_feeder(["s", ""])
    rc_b1 = main(
        ["cargar", "--file", str(batch1_file), "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(ans_b1),
    )
    assert rc_b1 == 0
    out_b1 = console.export_text()
    assert "Aviso Informativo: Meta Total vs Base Trabajador" in out_b1

    # 6. Load 600 more worker pts -> 10,100 pts ($101 * 55% = $55.55 USD) -> PRIMARY ALERT!
    batch2_file = tmp_path / "batch2.txt"
    batch2_file.write_text(
        "Survey\tSurvey Completion - Survey for you!\t600 Points\tDec 6\n",
        encoding="utf-8",
    )
    ans_b2 = _make_prompt_feeder(["s"])
    rc_b2 = main(
        ["cargar", "--file", str(batch2_file), "--saldo", "12332", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(ans_b2),
    )
    assert rc_b2 == 0
    out_b2 = console.export_text()
    assert "ALERTA DE META (>= $100.00 USD BASE TRABAJADOR)" in out_b2
    assert "$55.55 USD" in out_b2
    assert "CUADRE EXACTO" in out_b2

    # 7. Final audit on migrated multi-cut workbook
    rc_audit_post = main(
        ["auditar", "--saldo-actual", "12332", "--config", str(cfg_path)],
        console=console,
    )
    assert rc_audit_post == 0

    # 8. Daily operational report on active Corte 3 (Pendiente) creates clean .txt
    rc_diario = main(["diario", "--config", str(cfg_path)], console=console)
    assert rc_diario == 0
    reports_files = list((tmp_path / "reports").glob("*.txt"))
    assert len(reports_files) == 1
    report_txt = reports_files[0].read_text(encoding="utf-8")
    assert "\x1b" not in report_txt
    assert "10,100" in report_txt
    assert "Elite Survey Bonus" not in report_txt


def test_cli_cargar_homogeneous_tail_and_assisted_rejection_hitl(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    cfg_path = _write_test_config(tmp_path, legacy_workbook_path)
    console = Console(record=True, width=120)

    raw_batch = (
        "Rejected\tSurvey\tSurvey Completion - Survey for you!\n"
        "Taken On Dec 4\t105 Points\tDec 5 info-blue\n"
        "Gift\tSurvey not a match\t2 Points\tDec 4\n"
        "Gift\tSurvey not a match\t2 Points\tDec 4\n"
    )
    # "1" = include ambiguous Gift, "" = accept suggestion, "s" = save, "" = omit saldo
    answers = _make_prompt_feeder(["1", "", "s", ""])
    rc = main(
        ["cargar", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
        stdin_text=raw_batch,
    )
    assert rc == 0
    output = console.export_text()
    assert "homogeneous_anchor" in output
    assert "Rejected (Reversión)" in output


def test_cli_cargar_via_editor_env_variable(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verify $EDITOR invocation over an empty temp file initializes a fresh workbook."""
    fake_editor = tmp_path / "fake_editor.py"
    fake_editor.write_text(
        "import pathlib, sys\n"
        "p = pathlib.Path(sys.argv[1])\n"
        "assert p.read_text(encoding='utf-8') == ''\n"
        "p.write_text('Survey\\tSurvey Completion!\\t150 Points\\t"
        "2026-12-05\\n', encoding='utf-8')\n",
        encoding="utf-8",
    )
    xlsx_fresh = tmp_path / "Nuevo_Control.xlsx"
    cfg_path = _write_test_config(tmp_path, xlsx_fresh)
    editor_cmd = f'"{sys.executable}" "{fake_editor}"'
    monkeypatch.setenv("EDITOR", editor_cmd)
    monkeypatch.setattr("sys.stdin.isatty", lambda: True)

    console = Console(record=True, width=120)
    answers = _make_prompt_feeder(["s", ""])
    rc = main(
        ["cargar", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
    )
    assert rc == 0
    assert xlsx_fresh.exists()


def test_cli_help_executes_cleanly() -> None:
    console = Console(record=True, width=120)
    assert main(["--help"], console=console) == 0
