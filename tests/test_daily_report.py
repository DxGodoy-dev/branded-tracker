"""Unit and integration tests for 'branded diario': filters, accounting rules, and .txt export."""

from __future__ import annotations

import json
import re
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path

import pytest
from rich.console import Console

from branded_tracker.cli import main
from branded_tracker.excel_repo import close_pending_cut, load_workbook_state
from branded_tracker.models import (
    CutRateInfo,
    DateFilterMode,
    StoredTransaction,
    TransactionStatus,
    load_app_config,
)
from branded_tracker.reports import format_daily_report_txt, save_daily_report_txt
from branded_tracker.rules import build_worker_daily_report, resolve_date_filter


def test_resolve_date_filter_day_week_month_range_and_shortcuts() -> None:
    ref = date(2026, 12, 6)  # Sunday of 2026-W49

    spec_hoy = resolve_date_filter(dia="hoy", reference_date=ref)
    assert spec_hoy.mode == DateFilterMode.DAY
    assert spec_hoy.start_date == date(2026, 12, 6)
    assert spec_hoy.end_date == date(2026, 12, 6)
    assert spec_hoy.slug == "dia_2026-12-06"

    spec_ayer = resolve_date_filter(dia="ayer", reference_date=ref)
    assert spec_ayer.start_date == date(2026, 12, 5)
    assert spec_ayer.slug == "dia_2026-12-05"

    # Week ISO shortcuts & mid-week date resolution (Monday..Sunday)
    spec_w_act = resolve_date_filter(semana="actual", reference_date=ref)
    assert spec_w_act.mode == DateFilterMode.WEEK
    assert spec_w_act.start_date == date(2026, 11, 30)
    assert spec_w_act.end_date == date(2026, 12, 6)
    assert spec_w_act.slug == "semana_2026-w49"

    spec_w_ant = resolve_date_filter(semana="anterior", reference_date=ref)
    assert spec_w_ant.start_date == date(2026, 11, 23)
    assert spec_w_ant.end_date == date(2026, 11, 29)
    assert spec_w_ant.slug == "semana_2026-w48"

    spec_w_mid = resolve_date_filter(semana="2026-12-03", reference_date=ref)
    assert spec_w_mid.start_date == date(2026, 11, 30)
    assert spec_w_mid.end_date == date(2026, 12, 6)
    assert spec_w_mid.slug == "semana_2026-w49"

    # ISO 53-week year (2026 has 53 ISO weeks)
    spec_w53 = resolve_date_filter(semana="2026-W53", reference_date=ref)
    assert spec_w53.start_date == date(2026, 12, 28)
    assert spec_w53.end_date == date(2027, 1, 3)

    # Month including January -> previous year December boundary
    spec_m_jan_prev = resolve_date_filter(mes="anterior", reference_date=date(2026, 1, 15))
    assert spec_m_jan_prev.start_date == date(2025, 12, 1)
    assert spec_m_jan_prev.end_date == date(2025, 12, 31)
    assert spec_m_jan_prev.slug == "mes_2025-12"

    spec_m_act = resolve_date_filter(mes="actual", reference_date=ref)
    assert spec_m_act.start_date == date(2026, 12, 1)
    assert spec_m_act.end_date == date(2026, 12, 31)

    # Open and closed custom ranges
    spec_range = resolve_date_filter(desde="2026-11-26", hasta="2026-12-04")
    assert spec_range.mode == DateFilterMode.RANGE
    assert spec_range.start_date == date(2026, 11, 26)
    assert spec_range.end_date == date(2026, 12, 4)
    assert spec_range.slug == "rango_2026-11-26_a_2026-12-04"

    spec_open_start = resolve_date_filter(desde="2026-12-01")
    assert spec_open_start.start_date == date(2026, 12, 1)
    assert spec_open_start.end_date is None

    # Default resolves to active pending cut and sanitizes slug strictly
    cuts = [
        CutRateInfo("Corte 1 (Pagado)", 1, True, Decimal("0.50")),
        CutRateInfo("Corte 2 (Pendiente)", 2, False, Decimal("0.50")),
    ]
    spec_def = resolve_date_filter(cut_rates=cuts)
    assert spec_def.mode == DateFilterMode.PENDING_CUT
    assert spec_def.corte_name == "Corte 2 (Pendiente)"
    assert re.fullmatch(r"[a-z0-9_-]+", spec_def.slug)
    assert spec_def.slug == "corte_2_pendiente"

    # Fallback when all cuts are paid
    paid_cuts = [CutRateInfo("Corte 1 (Pagado)", 1, True, Decimal("0.50"))]
    spec_all_paid = resolve_date_filter(cut_rates=paid_cuts)
    assert spec_all_paid.mode == DateFilterMode.ALL
    assert spec_all_paid.slug == "todo_historial"


def test_resolve_date_filter_rejects_invalid_and_conflicting_inputs() -> None:
    with pytest.raises(ValueError, match="mutuamente excluyentes"):
        resolve_date_filter(dia="2026-12-04", semana="actual")

    with pytest.raises(ValueError, match="mutuamente excluyentes"):
        resolve_date_filter(mes="2026-12", todo=True)

    with pytest.raises(ValueError, match="posterior"):
        resolve_date_filter(desde="2026-12-05", hasta="2026-12-01")

    with pytest.raises(ValueError, match="Semana ISO inválida"):
        resolve_date_filter(semana="2025-W53")

    with pytest.raises(ValueError, match="Fecha inválida"):
        resolve_date_filter(dia="2026-W49")

    with pytest.raises(ValueError, match="Mes fuera de rango"):
        resolve_date_filter(mes="2026-13")

    with pytest.raises(ValueError, match="Mes inválido"):
        resolve_date_filter(mes="2026-abc")


def test_build_worker_daily_report_excludes_non_worker_and_consolidates_split_dates(
    legacy_workbook_path: Path,
) -> None:
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))

    # Default pending cut: Corte 2 (Pendiente) = 4,830 pts ($48.30), continuous Nov 28..Dec 6
    spec_pending = resolve_date_filter(cut_rates=cuts)
    rep_pending = build_worker_daily_report(txs, spec_pending, reference_date=date(2026, 12, 6))

    dates_pending = [r.fecha for r in rep_pending.rows]
    assert dates_pending == [
        date(2026, 11, 28),
        date(2026, 11, 29),
        date(2026, 11, 30),
        date(2026, 12, 1),
        date(2026, 12, 2),
        date(2026, 12, 3),
        date(2026, 12, 4),
        date(2026, 12, 5),
        date(2026, 12, 6),
    ]
    assert rep_pending.is_continuous is True
    assert rep_pending.total_days == 9
    assert rep_pending.active_days == 4
    assert rep_pending.total_base_pts == 4830
    assert rep_pending.total_equivalente_usd == Decimal("48.30")

    # 2026-11-29 (Withdrawal + Leaderboard + Elite Survey Bonus) and 2026-12-02 (Withdrawal)
    # appear only as zero-activity calendar placeholders (no excluded amounts counted).
    nov29 = rep_pending.rows[1]
    assert nov29.fecha == date(2026, 11, 29)
    assert nov29.has_activity is False
    assert nov29.total_base_pts == 0
    assert nov29.equivalente_usd == Decimal("0.00")
    assert nov29.tasa_descalificacion_pct == Decimal("0.00")

    dec2 = rep_pending.rows[4]
    assert dec2.fecha == date(2026, 12, 2)
    assert dec2.has_activity is False
    assert dec2.total_base_pts == 0

    # 2026-11-30 has ONLY a reversal (-68 pts) -> active day with zero-division guard -> 0.00%
    row_nov30 = rep_pending.rows[2]
    assert row_nov30.fecha == date(2026, 11, 30)
    assert row_nov30.has_activity is True
    assert row_nov30.cant_reversiones == 1
    assert row_nov30.reversiones_pts == -68
    assert row_nov30.total_base_pts == -68
    assert row_nov30.equivalente_usd == Decimal("-0.68")
    assert row_nov30.tasa_descalificacion_pct == Decimal("0.00")

    # Verify horizontal invariant on every single row
    for r in rep_pending.rows:
        assert (
            r.pts_encuestas + r.pts_no_calif + r.pts_perfil_poll_quick + r.reversiones_pts
            == r.total_base_pts
        )
        assert r.equivalente_usd == (Decimal(r.total_base_pts) / Decimal("100")).quantize(
            Decimal("0.01")
        )

    # Full history (--todo) without --incluir-vacios stays sparse: excluded-only dates are absent
    rep_all = build_worker_daily_report(txs, resolve_date_filter(todo=True))
    assert rep_all.is_continuous is False
    dates_all = [r.fecha for r in rep_all.rows]
    assert date(2026, 11, 8) not in dates_all
    assert date(2026, 11, 16) not in dates_all
    assert date(2026, 11, 20) not in dates_all
    assert date(2026, 11, 22) not in dates_all
    assert date(2026, 11, 25) not in dates_all
    assert date(2026, 11, 29) not in dates_all
    assert date(2026, 12, 2) not in dates_all

    nov28_rows = [r for r in rep_all.rows if r.fecha == date(2026, 11, 28)]
    assert len(nov28_rows) == 1
    assert nov28_rows[0].cant_encuestas == 2
    assert nov28_rows[0].pts_encuestas == 320
    assert nov28_rows[0].cant_perfil_poll_quick == 3
    assert nov28_rows[0].pts_perfil_poll_quick == 12
    assert nov28_rows[0].total_base_pts == 332
    assert nov28_rows[0].equivalente_usd == Decimal("3.32")
    assert rep_all.total_base_pts == 4790 + 4830


def test_build_worker_daily_report_reversal_only_period_zero_division_guard() -> None:
    txs = [
        StoredTransaction(
            row_number=2,
            fecha=date(2026, 11, 30),
            estado=TransactionStatus.REJECTED_REVERSAL,
            tipo="Survey",
            detalles="Survey Completion - Taken On Nov 26",
            puntos=68,
            retiro_usd=None,
            corte="Corte 2 (Pendiente)",
        )
    ]
    report = build_worker_daily_report(txs, resolve_date_filter(dia="2026-11-30"))
    assert len(report.rows) == 1
    assert report.total_base_pts == -68
    assert report.total_tasa_descalificacion_pct == Decimal("0.00")


def test_legacy_config_without_reports_dir_defaults_to_reports(tmp_path: Path) -> None:
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(
        json.dumps(
            {
                "excel_path": "Control.xlsx",
                "backup_dir": ".backups",
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": "nano",
            }
        ),
        encoding="utf-8",
    )
    cfg = load_app_config(cfg_path)
    assert cfg.reports_dir == tmp_path.resolve() / "reports"


def test_cli_diario_txt_export_no_ansi_and_no_guardar(
    legacy_workbook_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 6))
    reports_dir = tmp_path / "custom_reports"
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(
        json.dumps(
            {
                "excel_path": str(legacy_workbook_path),
                "backup_dir": str(tmp_path / ".backups"),
                "reports_dir": str(reports_dir),
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": "nano",
            }
        ),
        encoding="utf-8",
    )

    # 1. --no-guardar renders Rich table without creating any file
    console_no_save = Console(record=True, width=140)
    rc_no_save = main(
        ["diario", "--semana", "2026-W49", "--no-guardar", "--config", str(cfg_path)],
        console=console_no_save,
    )
    assert rc_no_save == 0
    out_no_save = console_no_save.export_text()
    assert "4,830" not in out_no_save  # Nov 28 is in W48, Nov 30..Dec 4 is in W49 (4,818 pts)
    assert "4,818" in out_no_save
    assert not reports_dir.exists()

    # 2. Default saves timestamped .txt without ANSI codes (continuous Nov 28..Dec 6)
    console_save = Console(record=True, width=140)
    rc_save = main(
        ["diario", "--config", str(cfg_path)],
        console=console_save,
    )
    assert rc_save == 0
    txt_files = list(reports_dir.glob("*.txt"))
    assert len(txt_files) == 1
    saved_file = txt_files[0]
    assert re.fullmatch(
        r"resumen_diario_corte_2_pendiente_\d{8}_\d{6}\.txt",
        saved_file.name,
    )
    content = saved_file.read_text(encoding="utf-8")
    assert "\x1b" not in content
    assert "4,830" in content
    assert "$48.30" in content
    assert "Elite Survey Bonus" not in content
    assert "659" not in content
    assert "662" not in content
    assert "32.73" not in content
    assert "2026-11-29 (-)" in content
    assert "TOTAL (9 días | 4 con actividad)" in content

    # 3. Date with only excluded Withdrawal/Bonus returns 0 rows and creates NO .txt
    console_empty = Console(record=True, width=140)
    rc_empty = main(
        ["diario", "--dia", "2026-11-29", "--config", str(cfg_path)],
        console=console_empty,
    )
    assert rc_empty == 0
    assert "Sin actividad de base trabajador" in console_empty.export_text()
    assert len(list(reports_dir.glob("*.txt"))) == 1  # No extra .txt created

    # 4. Conflicting filters return exit code 2 cleanly
    console_err = Console(record=True, width=120)
    rc_err = main(
        ["diario", "--dia", "2026-12-04", "--mes", "2026-12", "--config", str(cfg_path)],
        console=console_err,
    )
    assert rc_err == 2
    assert "mutuamente excluyentes" in console_err.export_text()


def test_format_daily_report_txt_deterministic_timestamp(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    report = build_worker_daily_report(
        txs,
        resolve_date_filter(cut_rates=cuts),
        reference_date=date(2026, 12, 6),
    )
    fixed_ts = datetime(2026, 12, 6, 23, 30, 15)
    out = save_daily_report_txt(
        report,
        tmp_path,
        excel_name="Control_Ganancias_Branded_Surveys.xlsx",
        now=fixed_ts,
    )
    assert out.name == "resumen_diario_corte_2_pendiente_20261206_233015.txt"
    txt = format_daily_report_txt(
        report,
        excel_name="Control_Ganancias_Branded_Surveys.xlsx",
        generated_at=fixed_ts,
    )
    assert out.read_text(encoding="utf-8") == txt
    assert "\x1b" not in txt
    assert "Generado: 2026-12-06 23:30:15" in txt
    assert "Cobertura: 9 días calendario (4 con actividad, 5 sin actividad)" in txt
    assert "TOTAL (9 días | 4 con actividad)" in txt
    assert "Leyenda: (-)" in txt


def test_continuous_timeline_clock_skew_does_not_truncate_future_cut_txs(
    legacy_workbook_path: Path,
) -> None:
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    spec = resolve_date_filter(cut_rates=cuts, reference_date=date(2026, 12, 1))
    report = build_worker_daily_report(txs, spec, reference_date=date(2026, 12, 1))
    assert [r.fecha for r in report.rows] == [
        date(2026, 11, 28) + timedelta(days=i) for i in range(7)
    ]
    assert report.total_base_pts == 4830


def test_empty_newly_opened_pending_cut_renders_continuous_zero_days(
    legacy_workbook_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    backup_dir = tmp_path / ".backups"
    reports_dir = tmp_path / "reports_empty_cut"
    close_pending_cut(
        legacy_workbook_path,
        backup_dir,
        "Corte 2 (Pendiente)",
        Decimal("24.15"),
        Decimal("0.55"),
    )
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(
        json.dumps(
            {
                "excel_path": str(legacy_workbook_path),
                "backup_dir": str(backup_dir),
                "reports_dir": str(reports_dir),
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": "nano",
            }
        ),
        encoding="utf-8",
    )

    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 7))
    console = Console(record=True, width=140)
    rc = main(["diario", "--config", str(cfg_path)], console=console)
    assert rc == 0
    out = console.export_text()
    assert "0 días con actividad" in out
    assert "TOTAL (4 días | 0 con actividad)" in out
    assert "2026-12-04 (-)" in out
    assert "2026-12-07 (-)" in out
    txt_files = list(reports_dir.glob("*.txt"))
    assert len(txt_files) == 1
    txt_content = txt_files[0].read_text(encoding="utf-8")
    assert "\x1b" not in txt_content
    assert "TOTAL (4 días | 0 con actividad)" in txt_content


def test_explicit_filters_with_incluir_vacios_flag(
    legacy_workbook_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 6))
    txs, _ = load_workbook_state(legacy_workbook_path, Decimal("0.55"))

    # Without include_empty_days -> sparse (only Nov 30, Dec 3, Dec 4)
    spec_sparse = resolve_date_filter(semana="2026-W49", include_empty_days=False)
    rep_sparse = build_worker_daily_report(txs, spec_sparse, reference_date=date(2026, 12, 6))
    assert [r.fecha for r in rep_sparse.rows] == [
        date(2026, 11, 30),
        date(2026, 12, 3),
        date(2026, 12, 4),
    ]
    assert rep_sparse.is_continuous is False

    # With include_empty_days=True -> full 7-day ISO week Mon..Sun
    spec_full = resolve_date_filter(semana="2026-W49", include_empty_days=True)
    rep_full = build_worker_daily_report(txs, spec_full, reference_date=date(2026, 12, 6))
    assert len(rep_full.rows) == 7
    assert rep_full.total_days == 7
    assert rep_full.active_days == 3
    assert rep_full.is_continuous is True
    assert rep_full.total_base_pts == 4818

    # CLI --semana --incluir-vacios --no-guardar
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(
        json.dumps(
            {
                "excel_path": str(legacy_workbook_path),
                "backup_dir": str(tmp_path / ".backups"),
                "reports_dir": str(tmp_path / "reports"),
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": "nano",
            }
        ),
        encoding="utf-8",
    )
    console = Console(record=True, width=140)
    rc = main(
        [
            "diario",
            "--semana",
            "2026-W49",
            "--incluir-vacios",
            "--no-guardar",
            "--config",
            str(cfg_path),
        ],
        console=console,
    )
    assert rc == 0
    assert "TOTAL (7 días | 3 con actividad)" in console.export_text()
