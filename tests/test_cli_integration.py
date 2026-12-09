"""End-to-end integration tests for CLI commands (cargar, corte, estado, auditar)."""

from __future__ import annotations

import json
import sys
from collections.abc import Iterator
from datetime import date
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest
from rich.console import Console

from branded_tracker.cli import main
from branded_tracker.excel_repo import (
    SHEET_TRANSACCIONES,
    TX_HEADERS,
    load_workbook_state,
    save_workbook_state,
)
from branded_tracker.models import CutRateInfo, TransactionStatus


def _write_test_config(
    tmp_path: Path,
    xlsx_path: Path,
    editor: str = "nano",
    sync_copy_path: str | None = None,
) -> Path:
    cfg = tmp_path / "config.json"
    cfg.write_text(
        json.dumps(
            {
                "excel_path": str(xlsx_path),
                "backup_dir": str(tmp_path / ".backups"),
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": editor,
                "sync_copy_path": sync_copy_path,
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
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 9))
    cfg_path = _write_test_config(tmp_path, legacy_workbook_path)
    console = Console(record=True, width=120)

    # 1. Read-only estado on legacy workbook
    rc_estado = main(["estado", "--config", str(cfg_path)], console=console)
    assert rc_estado == 0
    out_estado = console.export_text()
    assert "Corte 2 (Pendiente)" in out_estado
    assert "50%" in out_estado
    assert "1,532 pts" in out_estado
    assert "Inicio: 2026-11-28 | Cierre: En curso (12 días transcurridos)" in out_estado
    assert "Corte 1 (Pagado) (2026-11-02 a 2026-11-28)" in out_estado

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
    assert "Inicio: 2026-11-28 | Cierre proyectado: 2026-12-04 (7 días)" in out_corte
    assert "Corte 3 (Pendiente)" in out_corte
    assert "Inicio: 2026-12-04" in out_corte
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


def test_cli_cargar_homogeneous_tail_and_auto_rejection_panel(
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
    # "1" = include ambiguous Gift, "s" = save (NO prompt for Rejected!), "" = omit saldo
    answers = _make_prompt_feeder(["1", "s", ""])
    rc = main(
        ["cargar", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
        stdin_text=raw_batch,
    )
    assert rc == 0
    output = console.export_text()
    assert "homogeneous_anchor" in output
    assert "Clasificación Automática de Encuestas Rechazadas" in output
    assert "Rejected (Reversión)" in output
    assert "Seleccione clasificación" not in output


def test_cli_cargar_via_editor_env_variable(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verify $EDITOR invocation over an empty temp file after confirming BUG-01."""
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
    # "s" = confirm missing workbook initialization, "s" = confirm save, "" = omit saldo
    answers = _make_prompt_feeder(["s", "s", ""])
    rc = main(
        ["cargar", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
    )
    assert rc == 0
    assert xlsx_fresh.exists()
    assert "Archivo Excel No Encontrado" in console.export_text()


def test_cli_cargar_auto_rejection_panel_reversal_and_no_credit_without_prompts(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    cfg_path = _write_test_config(tmp_path, legacy_workbook_path)
    console = Console(record=True, width=120)

    raw_batch = (
        "Rejected\tSurvey\tSurvey Completion - Survey for you!\n"
        "Taken On Dec 4\t105 Points\tDec 5\n"
        "Rejected\tSurvey\tSurvey Completion - Survey for you!\n"
        "Taken On Dec 4\t105 Points\tDec 5\n"
        "Rejected\tSurvey\tSurvey Completion - Survey for you!\n"
        "Taken On Dec 3\t77 Points\tDec 5\n"
    )
    # Only 2 prompts total: confirm write ("s") and omit saldo ("")
    answers = _make_prompt_feeder(["s", ""])
    rc = main(
        ["cargar", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
        stdin_text=raw_batch,
    )
    assert rc == 0
    out = console.export_text()
    assert "Desacreditadas automáticamente" in out
    assert "Ignoradas automáticamente" in out
    assert "Excel fila" in out
    assert "anti doble-reversión" in out
    assert "Seleccione clasificación" not in out

    txs, _ = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    dec5_txs = [tx for tx in txs if tx.fecha.isoformat() == "2026-12-05"]
    assert [(tx.puntos, tx.estado) for tx in dec5_txs] == [
        (77, TransactionStatus.REJECTED_NO_CREDIT),
        (105, TransactionStatus.REJECTED_REVERSAL),
        (105, TransactionStatus.REJECTED_NO_CREDIT),
    ]


def test_cli_cargar_missing_excel_aborts_before_editor_on_default_no(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    marker_file = tmp_path / "editor_was_invoked.txt"
    trap_editor = tmp_path / "trap_editor.py"
    trap_editor.write_text(
        "import pathlib, sys\n"
        f"pathlib.Path({str(marker_file)!r}).write_text('called')\n"
        "sys.exit(99)\n",
        encoding="utf-8",
    )
    xlsx_missing = tmp_path / "No_Existe.xlsx"
    cfg_path = _write_test_config(tmp_path, xlsx_missing)
    monkeypatch.setenv("EDITOR", f'"{sys.executable}" "{trap_editor}"')
    monkeypatch.setattr("sys.stdin.isatty", lambda: True)

    console = Console(record=True, width=120)
    answers = _make_prompt_feeder([""])  # Enter = No (default)
    rc = main(
        ["cargar", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
    )
    assert rc == 0
    out = console.export_text()
    assert "Archivo Excel No Encontrado" in out
    assert str(xlsx_missing.resolve()) in out
    assert not marker_file.exists()
    assert not xlsx_missing.exists()
    assert not (tmp_path / ".backups").exists()


def test_cli_cargar_empty_excel_zero_rows_aborts_and_allows_confirmed_load(
    tmp_path: Path,
) -> None:
    empty_xlsx = tmp_path / "Libro_Vacio.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = SHEET_TRANSACCIONES
    ws.append(list(TX_HEADERS))
    wb.save(empty_xlsx)
    wb.close()

    cfg_path = _write_test_config(tmp_path, empty_xlsx)
    batch_file = tmp_path / "batch.txt"
    batch_file.write_text(
        "Survey\tSurvey Completion - Survey for you!\t150 Points\t2026-12-05\n",
        encoding="utf-8",
    )

    # First run: answer "n" -> abort cleanly with 0 backups and 0 transactions
    console_abort = Console(record=True, width=120)
    ans_abort = _make_prompt_feeder(["n"])
    rc_abort = main(
        ["cargar", "--file", str(batch_file), "--config", str(cfg_path)],
        console=console_abort,
        prompt_fn=lambda _p: next(ans_abort),
    )
    assert rc_abort == 0
    assert "Libro Excel Sin Transacciones" in console_abort.export_text()
    assert not (tmp_path / ".backups").exists()
    txs_after_abort, _ = load_workbook_state(empty_xlsx, Decimal("0.55"))
    assert txs_after_abort == []

    # Second run: answer "s" to confirm empty load, then "s" to save, "" omit saldo
    console_ok = Console(record=True, width=120)
    ans_ok = _make_prompt_feeder(["s", "s", ""])
    rc_ok = main(
        ["cargar", "--file", str(batch_file), "--config", str(cfg_path)],
        console=console_ok,
        prompt_fn=lambda _p: next(ans_ok),
    )
    assert rc_ok == 0
    txs_after_ok, _ = load_workbook_state(empty_xlsx, Decimal("0.55"))
    assert len(txs_after_ok) == 1


def test_cli_cargar_gap_warning_shown_non_blocking_and_suppressed_with_anchor(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    cfg_path = _write_test_config(tmp_path, legacy_workbook_path)

    # Case A: legacy_workbook_path ends 2026-12-04; batch starts 2026-12-06 -> 1-day gap warning
    console_gap = Console(record=True, width=120)
    ans_gap = _make_prompt_feeder(["s", ""])  # Non-blocking: no extra prompt!
    rc_gap = main(
        ["cargar", "--config", str(cfg_path)],
        console=console_gap,
        prompt_fn=lambda _p: next(ans_gap),
        stdin_text="Survey\tSurvey Completion - Survey for you!\t120 Points\t2026-12-06\n",
    )
    assert rc_gap == 0
    out_gap = console_gap.export_text()
    assert "Gap Warning" in out_gap
    assert "1 día calendario" in out_gap
    assert "2026-12-05" in out_gap
    assert "Se guardaron 1 transacciones" in out_gap

    # Case B: batch overlaps diverse anchor on Dec 4 + Dec 6, then jumps to Dec 9 -> suppressed!
    raw_anchored = (
        "Survey\tSurvey Completion - Survey for you!\t200 Points\t2026-12-09\n"
        "Survey\tSurvey Completion - Survey for you!\t120 Points\t2026-12-06\n"
        "Gift\tSurvey not a match\t2 Points\t2026-12-04\n"
    )
    console_no_gap = Console(record=True, width=120)
    ans_no_gap = _make_prompt_feeder(["s", ""])
    rc_no_gap = main(
        ["cargar", "--config", str(cfg_path)],
        console=console_no_gap,
        prompt_fn=lambda _p: next(ans_no_gap),
        stdin_text=raw_anchored,
    )
    assert rc_no_gap == 0
    out_no_gap = console_no_gap.export_text()
    assert "Gap Warning" not in out_no_gap
    assert "Se guardaron 1 transacciones" in out_no_gap


def test_cli_help_executes_cleanly() -> None:
    console = Console(record=True, width=120)
    assert main(["--help"], console=console) == 0


def test_cli_estado_empty_corte1_displays_clean_start_without_none(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 9))
    empty_xlsx = tmp_path / "Corte1_Vacio.xlsx"
    save_workbook_state(
        empty_xlsx,
        tmp_path / ".backups",
        [],
        [CutRateInfo("Corte 1 (Pendiente)", 1, False, Decimal("0.55"), None, None)],
    )
    cfg_path = _write_test_config(tmp_path, empty_xlsx)
    console = Console(record=True, width=120)
    rc = main(["estado", "--config", str(cfg_path)], console=console)
    assert rc == 0
    out = console.export_text()
    assert "Inicio: Sin registros aún | Cierre: En curso" in out
    assert "None" not in out


def test_cli_corte_fecha_cierre_validation_and_manual_override(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    cfg_path = _write_test_config(tmp_path, legacy_workbook_path)

    # Invalid format returns exit code 2
    console_bad_fmt = Console(record=True, width=120)
    rc_bad_fmt = main(
        ["corte", "--fecha-cierre", "2026/12/05", "--config", str(cfg_path)],
        console=console_bad_fmt,
    )
    assert rc_bad_fmt == 2
    assert "YYYY-MM-DD" in console_bad_fmt.export_text()

    # Close date earlier than last transaction in cut returns exit code 2
    console_early = Console(record=True, width=120)
    rc_early = main(
        ["corte", "--fecha-cierre", "2026-12-03", "--config", str(cfg_path)],
        console=console_early,
    )
    assert rc_early == 2
    assert "última transacción" in console_early.export_text()

    # Valid manual close date overrides projected close and sets Corte 3 Fecha Inicio
    console_ok = Console(record=True, width=120)
    answers = _make_prompt_feeder(["", "s"])
    rc_ok = main(
        ["corte", "--fecha-cierre", "2026-12-05", "--config", str(cfg_path)],
        console=console_ok,
        prompt_fn=lambda _p: next(answers),
    )
    assert rc_ok == 0
    out_ok = console_ok.export_text()
    assert "Cierre proyectado: 2026-12-05 (8 días)" in out_ok
    assert "Inicio: 2026-12-05 | Cierre: En curso" in out_ok


def test_cli_sync_copy_path_cargar_corte_estado_and_non_blocking_warning(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    # 1. Folder containing Rich markup brackets [Drive] verifies markup escaping
    drive_dir = tmp_path / "Google [Drive]"
    drive_dir.mkdir()
    cfg_dir = _write_test_config(tmp_path, legacy_workbook_path, sync_copy_path=str(drive_dir))

    # 'estado' shows discreet Sync Drive line when configured
    c_estado = Console(record=True, width=140)
    assert main(["estado", "--config", str(cfg_dir)], console=c_estado) == 0
    assert f"Sync Drive: {drive_dir}" in c_estado.export_text()

    # Cancelled cargar & 0-new-rows cargar must NOT trigger sync
    batch_dup = tmp_path / "dup.txt"
    batch_dup.write_text("Gift\tSurvey not a match\t2 Points\tDec 4\n", encoding="utf-8")
    c_cancel = Console(record=True, width=140)
    ans_cancel = _make_prompt_feeder(["2", "n"])
    assert (
        main(
            ["cargar", "--file", str(batch_dup), "--config", str(cfg_dir)],
            console=c_cancel,
            prompt_fn=lambda _p: next(ans_cancel),
        )
        == 0
    )
    assert "Copia sincronizada" not in c_cancel.export_text()
    assert not (drive_dir / legacy_workbook_path.name).exists()

    # Successful cargar triggers sync into directory target
    batch_new = tmp_path / "new.txt"
    batch_new.write_text(
        "Survey\tSurvey Completion - Survey for you!\t150 Points\tDec 5\n",
        encoding="utf-8",
    )
    c_cargar = Console(record=True, width=140)
    ans_cargar = _make_prompt_feeder(["s", ""])
    rc_cargar = main(
        ["cargar", "--file", str(batch_new), "--config", str(cfg_dir)],
        console=c_cargar,
        prompt_fn=lambda _p: next(ans_cargar),
    )
    assert rc_cargar == 0
    synced_in_dir = drive_dir / legacy_workbook_path.name
    assert synced_in_dir.exists()
    assert synced_in_dir.read_bytes() == legacy_workbook_path.read_bytes()
    assert f"Copia sincronizada en: {synced_in_dir}" in " ".join(c_cargar.export_text().split())

    # Successful corte triggers sync into explicit .xlsx target
    xlsx_target = tmp_path / "Drive_Mirror [v2].xlsx"
    cfg_file = _write_test_config(tmp_path, legacy_workbook_path, sync_copy_path=str(xlsx_target))
    c_corte = Console(record=True, width=140)
    ans_corte = _make_prompt_feeder(["", "s"])
    rc_corte = main(
        ["corte", "--config", str(cfg_file)],
        console=c_corte,
        prompt_fn=lambda _p: next(ans_corte),
    )
    assert rc_corte == 0
    assert xlsx_target.exists()
    assert xlsx_target.read_bytes() == legacy_workbook_path.read_bytes()
    assert f"Copia sincronizada en: {xlsx_target}" in " ".join(c_corte.export_text().split())

    # Unmounted/missing sync_copy_path shows yellow non-blocking warning and returns 0
    unmounted_path = tmp_path / "mnt_missing" / "GoogleDrive" / "MyDrive"
    cfg_unmounted = _write_test_config(
        tmp_path, legacy_workbook_path, sync_copy_path=str(unmounted_path)
    )
    batch_c3 = tmp_path / "c3.txt"
    batch_c3.write_text(
        "Survey\tSurvey Completion - Survey for you!\t100 Points\tDec 6\n",
        encoding="utf-8",
    )
    c_warn = Console(record=True, width=140)
    ans_warn = _make_prompt_feeder(["s", ""])
    rc_warn = main(
        ["cargar", "--file", str(batch_c3), "--config", str(cfg_unmounted)],
        console=c_warn,
        prompt_fn=lambda _p: next(ans_warn),
    )
    assert rc_warn == 0
    warn_out = c_warn.export_text()
    assert "Fallo en Copia de Sincronización (No Bloqueante)" in warn_out
    assert "se guardaron correctamente" in warn_out
    assert not (tmp_path / "mnt_missing").exists()
    txs_final, _ = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    assert any(tx.fecha == date(2026, 12, 6) for tx in txs_final)

    # Without sync_copy_path configured, estado omits Sync Drive line
    cfg_none = _write_test_config(tmp_path, legacy_workbook_path, sync_copy_path=None)
    c_estado_none = Console(record=True, width=140)
    assert main(["estado", "--config", str(cfg_none)], console=c_estado_none) == 0
    assert "Sync Drive:" not in c_estado_none.export_text()
