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
from branded_tracker.excel_repo import close_pending_cut, load_workbook_state, save_workbook_state
from branded_tracker.models import (
    CutRateInfo,
    DateFilterMode,
    StoredTransaction,
    TransactionStatus,
    load_app_config,
)
from branded_tracker.reports import format_daily_report_txt, save_daily_report_txt
from branded_tracker.rules import (
    build_worker_daily_report,
    list_available_weeks,
    resolve_date_filter,
)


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


def test_resolve_date_filter_relative_weeks_and_validation() -> None:
    ref = date(2026, 12, 9)  # 2026-W50 (Mon Dec 7 .. Sun Dec 13)

    spec_0 = resolve_date_filter(semana="0", reference_date=ref)
    spec_act = resolve_date_filter(semana="actual", reference_date=ref)
    assert spec_0 == spec_act
    assert spec_0.start_date == date(2026, 12, 7)
    assert spec_0.end_date == date(2026, 12, 13)
    assert spec_0.slug == "semana_2026-w50"

    spec_m1 = resolve_date_filter(semana="-1", reference_date=ref)
    spec_ant = resolve_date_filter(semana="anterior", reference_date=ref)
    assert spec_m1 == spec_ant
    assert spec_m1.start_date == date(2026, 11, 30)
    assert spec_m1.end_date == date(2026, 12, 6)
    assert spec_m1.slug == "semana_2026-w49"

    spec_m2 = resolve_date_filter(semana="-2", reference_date=ref)
    assert spec_m2.start_date == date(2026, 11, 23)
    assert spec_m2.end_date == date(2026, 11, 29)
    assert spec_m2.slug == "semana_2026-w48"

    spec_m10 = resolve_date_filter(semana="-10", reference_date=ref)
    assert spec_m10.start_date == date(2026, 9, 28)
    assert spec_m10.end_date == date(2026, 10, 4)

    # ISO year boundary across 2026-W53 (53-week ISO year)
    spec_cross = resolve_date_filter(semana="-1", reference_date=date(2027, 1, 6))
    assert spec_cross.slug == "semana_2026-w53"
    assert spec_cross.start_date == date(2026, 12, 28)
    assert spec_cross.end_date == date(2027, 1, 3)

    for bad in ("1", "2", "+1", "+0", "-0"):
        with pytest.raises(ValueError, match="Índice de semana inválido"):
            resolve_date_filter(semana=bad, reference_date=ref)

    for bad_fmt in ("", "-1.5", "abc"):
        with pytest.raises(ValueError, match="Semana inválida"):
            resolve_date_filter(semana=bad_fmt, reference_date=ref)

    with pytest.raises(ValueError, match="fuera de rango"):
        resolve_date_filter(semana="-99999999", reference_date=ref)


def test_list_available_weeks_metrics_ordering_and_cross_year(
    legacy_workbook_path: Path,
) -> None:
    assert list_available_weeks([], reference_date=date(2026, 12, 9)) == []

    txs, _ = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    weeks = list_available_weeks(txs, reference_date=date(2026, 12, 9))

    # Ref 2026-12-09 (W50) adds current empty week + W49, W48, W47, W45 (W46 has 0 txs)
    assert [w.week_code for w in weeks] == [
        "2026-W50",
        "2026-W49",
        "2026-W48",
        "2026-W47",
        "2026-W45",
    ]
    assert [w.index for w in weeks] == [1, 2, 3, 4, 5]
    assert weeks[0].relative_label == "Semana actual"
    assert weeks[0].active_days == 0
    assert weeks[0].base_trabajador_pts == 0
    assert weeks[0].equivalente_usd == Decimal("0.00")

    # W49: Nov 30 (-68), Dec 3 (4765), Dec 4 (121) -> 4818 pts (excludes Dec 2 Withdrawal)
    w49 = weeks[1]
    assert w49.relative_label == "Semana pasada"
    assert w49.range_label == "Lun 30 nov -> Dom 06 dic 2026"
    assert w49.active_days == 3
    assert w49.base_trabajador_pts == 4818
    assert w49.equivalente_usd == Decimal("48.18")

    # W47: Nov 16 has ONLY Rejected (Sin crédito) 69 pts + Nov 20 Withdrawal + Nov 22 Leaderboard
    # -> 0 worker-base active days and 0 pts!
    w47 = weeks[3]
    assert w47.relative_label == "Hace 3 semanas"
    assert w47.active_days == 0
    assert w47.base_trabajador_pts == 0

    # Cross-year formatting + future clock skew fallback label
    cross_txs = [
        StoredTransaction(
            row_number=2,
            fecha=date(2026, 12, 30),
            estado=TransactionStatus.APPROVED,
            tipo="Survey",
            detalles="Survey Completion",
            puntos=250,
            retiro_usd=None,
            corte="Corte 1 (Pendiente)",
        )
    ]
    cross_weeks = list_available_weeks(cross_txs, reference_date=date(2026, 12, 20))
    assert cross_weeks[0].week_code == "2026-W53"
    assert cross_weeks[0].relative_label == "2026-W53"
    assert cross_weeks[0].range_label == "Lun 28 dic 2026 -> Dom 03 ene 2027"
    assert cross_weeks[0].base_trabajador_pts == 250


def test_cli_diario_semana_relative_and_argparse_forms(
    legacy_workbook_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 9))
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

    # Space form: --semana -1
    c_space = Console(record=True, width=140)
    rc_space = main(
        ["diario", "--semana", "-1", "--no-guardar", "--config", str(cfg_path)],
        console=c_space,
    )
    assert rc_space == 0
    out_space = c_space.export_text()
    assert "2026-W49" in out_space
    assert "4,818" in out_space

    # Equals form: --semana=-1
    c_eq = Console(record=True, width=140)
    rc_eq = main(
        ["diario", "--semana=-1", "--no-guardar", "--config", str(cfg_path)],
        console=c_eq,
    )
    assert rc_eq == 0
    assert c_eq.export_text() == out_space

    # --semana 0 (current W50 -> 0 rows) and --semana -2 with flags
    c_zero = Console(record=True, width=140)
    assert main(["diario", "--semana", "0", "--config", str(cfg_path)], console=c_zero) == 0
    assert "2026-W50" in c_zero.export_text()

    c_m2 = Console(record=True, width=140)
    rc_m2 = main(
        ["diario", "--semana", "-2", "--incluir-vacios", "--no-guardar", "--config", str(cfg_path)],
        console=c_m2,
    )
    assert rc_m2 == 0
    out_m2 = c_m2.export_text()
    assert "2026-W48" in out_m2
    assert "TOTAL (7 días | 2 con actividad)" in out_m2

    # Positive integer rejected cleanly with code 2
    c_pos = Console(record=True, width=140)
    assert main(["diario", "--semana", "2", "--config", str(cfg_path)], console=c_pos) == 2
    assert "Índice de semana inválido" in c_pos.export_text()

    # Invalid --semana value '-x' and unknown short flag '-x' both exit with code 2
    c_bad_val = Console(record=True, width=140)
    assert main(["diario", "--semana", "-x", "--config", str(cfg_path)], console=c_bad_val) == 2
    assert "Semana inválida" in c_bad_val.export_text()

    c_bad_flag = Console(record=True, width=140)
    assert main(["diario", "-x", "--config", str(cfg_path)], console=c_bad_flag) == 2
    assert "branded diario --help" in c_bad_flag.export_text()

    # Help flag -h works cleanly alongside --elegir-semana and standalone
    c_help = Console(record=True, width=140)
    assert main(["diario", "--elegir-semana", "-h"], console=c_help) == 0
    assert "branded diario" in c_help.export_text()

    c_help_direct = Console(record=True, width=140)
    assert main(["diario", "-h"], console=c_help_direct) == 0
    assert "--elegir-semana" in c_help_direct.export_text()


def test_cli_diario_semana_interactive_menu_flow(
    legacy_workbook_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 9))
    reports_dir = tmp_path / "reports"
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

    # 1. Invalid choice re-prompts cleanly, then selects #2 (2026-W49)
    ans_pick2 = iter(["99", "2"])
    c_pick2 = Console(record=True, width=140)
    rc_pick2 = main(
        [
            "diario",
            "--elegir-semana",
            "--incluir-vacios",
            "--no-guardar",
            "--config",
            str(cfg_path),
        ],
        console=c_pick2,
        prompt_fn=lambda _p: next(ans_pick2),
    )
    assert rc_pick2 == 0
    out_pick2 = c_pick2.export_text()
    assert "Semanas ISO Disponibles" in out_pick2
    assert "[1/2/3/4/5/c, Enter=1 (2026-W50)]" in out_pick2
    assert "Opción no válida" in out_pick2
    assert "TOTAL (7 días | 3 con actividad)" in out_pick2
    assert "4,818" in out_pick2

    # 1b. Short alias -S opens the exact same interactive week menu
    c_short = Console(record=True, width=140)
    rc_short = main(
        ["diario", "-S", "--no-guardar", "--config", str(cfg_path)],
        console=c_short,
        prompt_fn=lambda _p: "2",
    )
    assert rc_short == 0
    assert "4,818" in c_short.export_text()

    # 2. Enter selects default #1 (2026-W50)
    c_enter = Console(record=True, width=140)
    rc_enter = main(
        ["diario", "--elegir-semana", "--config", str(cfg_path)],
        console=c_enter,
        prompt_fn=lambda _p: "",
    )
    assert rc_enter == 0
    assert "2026-W50" in c_enter.export_text()

    # 3. 'c' cancels cleanly without creating .txt
    c_cancel = Console(record=True, width=140)
    rc_cancel = main(
        ["diario", "--elegir-semana", "--config", str(cfg_path)],
        console=c_cancel,
        prompt_fn=lambda _p: "c",
    )
    assert rc_cancel == 0
    assert "Selección de semana cancelada" in c_cancel.export_text()
    assert not reports_dir.exists()

    # 4. Mutually exclusive conflicts reject BEFORE prompting
    called = False

    def _fail_if_prompted(_p: str) -> str:
        nonlocal called
        called = True
        return "1"

    for conflict_argv in (
        ["diario", "--dia", "hoy", "--elegir-semana", "--config", str(cfg_path)],
        ["diario", "--elegir-semana", "--semana", "0", "--config", str(cfg_path)],
        ["diario", "-S", "--semana", "-1", "--config", str(cfg_path)],
    ):
        c_conflict = Console(record=True, width=140)
        rc_conflict = main(conflict_argv, console=c_conflict, prompt_fn=_fail_if_prompted)
        assert rc_conflict == 2
        assert called is False
        assert "mutuamente excluyentes" in c_conflict.export_text()

    # 5. EOFError without interactive input exits cleanly with code 1
    def _raise_eof(_p: str) -> str:
        raise EOFError("no tty")

    c_eof = Console(record=True, width=140)
    rc_eof = main(
        ["diario", "--elegir-semana", "--config", str(cfg_path)],
        console=c_eof,
        prompt_fn=_raise_eof,
    )
    assert rc_eof == 1
    assert "No hay entrada disponible" in c_eof.export_text()

    # 6. >5 weeks (append W50 tx + reference_date in W51 -> 6 weeks) uses compact 1..6/c hint
    txs_curr, cuts_curr = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    extra_w50 = StoredTransaction(
        row_number=len(txs_curr) + 2,
        fecha=date(2026, 12, 8),
        estado=TransactionStatus.APPROVED,
        tipo="Survey",
        detalles="Survey Completion - Extra",
        puntos=100,
        retiro_usd=None,
        corte="Corte 2 (Pendiente)",
    )
    save_workbook_state(
        legacy_workbook_path,
        tmp_path / ".backups",
        [*txs_curr, extra_w50],
        cuts_curr,
    )
    monkeypatch.setattr("branded_tracker.cli._current_date", lambda: date(2026, 12, 16))
    c_compact = Console(record=True, width=140)
    assert (
        main(
            ["diario", "--elegir-semana", "--config", str(cfg_path)],
            console=c_compact,
            prompt_fn=lambda _p: "c",
        )
        == 0
    )
    assert "[1..6/c, Enter=1 (2026-W51)]" in c_compact.export_text()

    # 7. Empty workbook informs cleanly without crash and exits 0
    empty_xlsx = tmp_path / "Vacio.xlsx"
    save_workbook_state(
        empty_xlsx,
        tmp_path / ".backups",
        [],
        [CutRateInfo("Corte 1 (Pendiente)", 1, False, Decimal("0.55"))],
    )
    empty_cfg = tmp_path / "empty_config.json"
    empty_cfg.write_text(
        json.dumps({"excel_path": str(empty_xlsx), "backup_dir": str(tmp_path / ".backups")}),
        encoding="utf-8",
    )
    c_empty = Console(record=True, width=140)
    assert main(["diario", "--elegir-semana", "--config", str(empty_cfg)], console=c_empty) == 0
    assert "aún no tiene transacciones registradas" in c_empty.export_text()
