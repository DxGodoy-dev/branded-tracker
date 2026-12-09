"""Unit tests for rules.py: Decimal accounting, Rejected suggestion, rates, and $100 alerts."""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from branded_tracker.excel_repo import load_workbook_state
from branded_tracker.models import (
    CutRateInfo,
    CutSummary,
    DeduplicationResult,
    ParsedRecord,
    StoredTransaction,
    TransactionStatus,
)
from branded_tracker.rules import (
    build_worker_daily_report,
    classify_rejected_records,
    compute_conciliation,
    compute_cut_elapsed_days,
    compute_projected_close_date,
    detect_date_gap,
    evaluate_threshold_alert,
    resolve_cut_dates,
    resolve_cut_rate,
    resolve_date_filter,
    summarize_cuts,
)


def test_real_workbook_accounting_and_conciliation_exact_decimal(
    legacy_workbook_path: Path,
) -> None:
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    summaries = summarize_cuts(txs, cuts)
    assert len(summaries) == 2

    c1, c2 = summaries[0], summaries[1]
    assert c1.corte == "Corte 1 (Pagado)"
    assert c1.tasa == Decimal("0.50")
    assert c1.base_neta_trabajador_pts == 4790
    assert c1.comision_calculada_usd == Decimal("23.95")
    assert c1.pago_real_usd == Decimal("26.00")
    assert c1.bono_motivacional_usd == Decimal("2.05")
    assert c1.ganancia_neta_propia_usd == Decimal("23.13")

    assert c2.corte == "Corte 2 (Pendiente)"
    assert c2.tasa == Decimal("0.50")
    assert c2.base_neta_trabajador_pts == 4830
    assert c2.comision_calculada_usd == Decimal("24.15")
    assert c2.bonos_pts == 662
    assert c2.reversiones_pts == -68
    assert c2.ganancia_neta_propia_usd == Decimal("30.77")

    concil = compute_conciliation(summaries)
    assert concil.produccion_neta_acumulada_pts == 10405
    assert concil.retiros_realizados_pts == -8873
    assert concil.saldo_teorico_pts == 1532
    assert concil.saldo_teorico_usd == Decimal("15.32")
    assert concil.bonos_motivacionales_usd == Decimal("2.05")


def test_classify_rejected_records_1_to_1_and_anti_double_reversal(
    legacy_workbook_path: Path,
) -> None:
    txs, _ = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    history_before_nov30 = [tx for tx in txs if tx.estado != TransactionStatus.REJECTED_REVERSAL]

    rec_match = ParsedRecord(
        fecha=date(2026, 11, 30),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Survey for you! - Taken On Nov 26",
        puntos=68,
        retiro_usd=None,
        taken_on_date=date(2026, 11, 26),
    )
    rec_no_credit = ParsedRecord(
        fecha=date(2026, 11, 16),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Survey for you! - Taken On Nov 3",
        puntos=69,
        retiro_usd=None,
        taken_on_date=date(2026, 11, 3),
    )
    resolved_first, resolutions_first = classify_rejected_records(
        [rec_match, rec_no_credit], history_before_nov30
    )
    assert len(resolutions_first) == 2
    assert resolved_first[0].estado == TransactionStatus.REJECTED_REVERSAL
    assert resolutions_first[0].match_source is not None
    assert "Excel fila" in resolutions_first[0].match_source
    assert resolved_first[1].estado == TransactionStatus.REJECTED_NO_CREDIT
    assert resolutions_first[1].match_source is None

    # Anti-double-reversal guard against existing REJECTED_REVERSAL in .xlsx
    resolved_already_used, res_used = classify_rejected_records([rec_match], txs)
    assert resolved_already_used[0].estado == TransactionStatus.REJECTED_NO_CREDIT
    assert "anti doble-reversión" in res_used[0].reason

    # Anti-double-reversal guard intra-batch: 1 Approved + 2 identical Rejected in same batch
    same_batch_approved = ParsedRecord(
        fecha=date(2026, 12, 5),
        estado=TransactionStatus.APPROVED,
        tipo="Survey",
        detalles="Survey Completion - Survey for you!",
        puntos=120,
        retiro_usd=None,
    )
    # Place Rejected BEFORE Approved on the same date to verify full-batch pooling
    rej_1 = ParsedRecord(
        fecha=date(2026, 12, 5),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Survey for you! - Taken On Dec 5",
        puntos=120,
        retiro_usd=None,
        taken_on_date=date(2026, 12, 5),
    )
    rej_2 = ParsedRecord(
        fecha=date(2026, 12, 5),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Survey for you! - Taken On Dec 5",
        puntos=120,
        retiro_usd=None,
        taken_on_date=date(2026, 12, 5),
    )
    resolved_intra, res_intra = classify_rejected_records([rej_1, same_batch_approved, rej_2], [])
    assert resolved_intra[0].estado == TransactionStatus.REJECTED_REVERSAL
    assert resolved_intra[1].estado == TransactionStatus.APPROVED
    assert resolved_intra[2].estado == TransactionStatus.REJECTED_NO_CREDIT
    assert res_intra[0].match_source is not None
    assert "Lote actual" in res_intra[0].match_source
    assert "anti doble-reversión" in res_intra[1].reason


def test_classify_rejected_records_partial_reversals_and_missing_metadata() -> None:
    existing = [
        StoredTransaction(
            row_number=2,
            fecha=date(2026, 12, 1),
            estado=TransactionStatus.APPROVED,
            tipo="Survey",
            detalles="Survey Completion - Survey for you!",
            puntos=80,
            retiro_usd=None,
            corte="Corte 3 (Pendiente)",
        ),
        StoredTransaction(
            row_number=3,
            fecha=date(2026, 12, 1),
            estado=TransactionStatus.APPROVED,
            tipo="Survey",
            detalles="Survey Completion - Survey for you!",
            puntos=80,
            retiro_usd=None,
            corte="Corte 3 (Pendiente)",
        ),
        StoredTransaction(
            row_number=4,
            fecha=date(2026, 12, 2),
            estado=TransactionStatus.REJECTED_REVERSAL,
            tipo="Survey",
            detalles="Survey Completion - Survey for you! - Taken On Dec 1",
            puntos=80,
            retiro_usd=None,
            corte="Corte 3 (Pendiente)",
        ),
    ]
    r1 = ParsedRecord(
        fecha=date(2026, 12, 3),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Survey for you! - Taken On Dec 1",
        puntos=80,
        retiro_usd=None,
        taken_on_date=date(2026, 12, 1),
    )
    r2 = ParsedRecord(
        fecha=date(2026, 12, 3),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Survey for you! - Taken On Dec 1",
        puntos=80,
        retiro_usd=None,
        taken_on_date=date(2026, 12, 1),
    )
    r_missing = ParsedRecord(
        fecha=date(2026, 12, 3),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Unknown",
        puntos=None,
        retiro_usd=None,
        taken_on_date=None,
    )
    resolved, resolutions = classify_rejected_records([r1, r2, r_missing], existing)
    assert resolved[0].estado == TransactionStatus.REJECTED_REVERSAL
    assert resolutions[0].match_source == "Excel fila 3 (Corte 3 (Pendiente))"
    assert resolved[1].estado == TransactionStatus.REJECTED_NO_CREDIT
    assert resolved[2].estado == TransactionStatus.REJECTED_NO_CREDIT


def test_detect_date_gap_cases() -> None:
    anchor_tx = StoredTransaction(
        row_number=2,
        fecha=date(2026, 12, 4),
        estado=TransactionStatus.APPROVED,
        tipo="Survey",
        detalles="Survey Completion",
        puntos=100,
        retiro_usd=None,
        corte="Corte 2 (Pendiente)",
    )
    rec_dec5 = ParsedRecord(
        fecha=date(2026, 12, 5),
        estado=TransactionStatus.APPROVED,
        tipo="Survey",
        detalles="Survey Completion",
        puntos=50,
        retiro_usd=None,
    )
    rec_dec6 = ParsedRecord(
        fecha=date(2026, 12, 6),
        estado=TransactionStatus.APPROVED,
        tipo="Survey",
        detalles="Survey Completion",
        puntos=50,
        retiro_usd=None,
    )
    rec_dec8 = ParsedRecord(
        fecha=date(2026, 12, 8),
        estado=TransactionStatus.APPROVED,
        tipo="Survey",
        detalles="Survey Completion",
        puntos=50,
        retiro_usd=None,
    )

    empty_dedup = DeduplicationResult((), (), (), (), (), "empty_excel")
    assert detect_date_gap([], empty_dedup) is None

    no_new_dedup = DeduplicationResult((), (), (), (), (), "tail_anchor")
    assert detect_date_gap([anchor_tx], no_new_dedup) is None

    consecutive_dedup = DeduplicationResult((rec_dec5,), (), (), (), (), "strictly_new")
    assert detect_date_gap([anchor_tx], consecutive_dedup) is None

    gap1_dedup = DeduplicationResult((rec_dec6,), (), (), (), (), "strictly_new")
    gap1 = detect_date_gap([anchor_tx], gap1_dedup)
    assert gap1 is not None
    assert gap1.last_excel_date == date(2026, 12, 4)
    assert gap1.first_new_date == date(2026, 12, 6)
    assert gap1.missing_start == date(2026, 12, 5)
    assert gap1.missing_end == date(2026, 12, 5)
    assert gap1.missing_days == 1

    gap3_dedup = DeduplicationResult((rec_dec8,), (), (), (), (), "strictly_new")
    gap3 = detect_date_gap([anchor_tx], gap3_dedup)
    assert gap3 is not None
    assert gap3.missing_start == date(2026, 12, 5)
    assert gap3.missing_end == date(2026, 12, 7)
    assert gap3.missing_days == 3

    # Suppressed when contiguous anchor matched
    anchored_dedup = DeduplicationResult((rec_dec8,), (), (), (), (anchor_tx,), "tail_anchor")
    assert detect_date_gap([anchor_tx], anchored_dedup) is None

    # Suppressed when merged resolved_new includes accepted ambiguous record bridging Dec 5
    assert detect_date_gap([anchor_tx], gap1_dedup, [rec_dec5, rec_dec6]) is None


def test_historical_rate_protection_50_to_55() -> None:
    default_55 = Decimal("0.55")
    assert resolve_cut_rate(1, None, default_55) == Decimal("0.50")
    assert resolve_cut_rate(2, None, default_55) == Decimal("0.50")
    assert resolve_cut_rate(3, None, default_55) == Decimal("0.55")
    assert resolve_cut_rate(4, None, default_55) == Decimal("0.55")
    assert resolve_cut_rate(3, Decimal("0.60"), default_55) == Decimal("0.60")


def test_threshold_alert_primary_vs_secondary() -> None:
    summary_secondary = CutSummary(
        corte="Corte 3 (Pendiente)",
        tasa=Decimal("0.55"),
        registros=80,
        pts_aprobados_brutos=10200,
        reversiones_pts=0,
        produccion_neta_pts=10200,
        produccion_neta_usd=Decimal("102.00"),
        bonos_pts=700,
        rechazadas_sin_credito_pts=0,
        base_neta_trabajador_pts=9500,
        comision_calculada_usd=Decimal("52.25"),
        pago_real_usd=Decimal("0"),
        bono_motivacional_usd=Decimal("0"),
        saldo_pendiente_usd=Decimal("52.25"),
        retiros_usd=Decimal("0"),
        ganancia_neta_propia_usd=Decimal("49.75"),
    )
    eval_sec = evaluate_threshold_alert(summary_secondary, Decimal("100.00"))
    assert eval_sec.worker_goal_reached is False
    assert eval_sec.total_only_reached is True

    summary_primary = CutSummary(
        corte="Corte 3 (Pendiente)",
        tasa=Decimal("0.55"),
        registros=85,
        pts_aprobados_brutos=10700,
        reversiones_pts=0,
        produccion_neta_pts=10700,
        produccion_neta_usd=Decimal("107.00"),
        bonos_pts=700,
        rechazadas_sin_credito_pts=0,
        base_neta_trabajador_pts=10000,
        comision_calculada_usd=Decimal("55.00"),
        pago_real_usd=Decimal("0"),
        bono_motivacional_usd=Decimal("0"),
        saldo_pendiente_usd=Decimal("55.00"),
        retiros_usd=Decimal("0"),
        ganancia_neta_propia_usd=Decimal("52.00"),
    )
    eval_pri = evaluate_threshold_alert(summary_primary, Decimal("100.00"))
    assert eval_pri.worker_goal_reached is True
    assert eval_pri.total_only_reached is False
    assert eval_pri.comision_acumulada_usd == Decimal("55.00")


def test_summarize_cuts_includes_empty_pending_cut() -> None:
    cuts = [
        CutRateInfo("Corte 1 (Pagado)", 1, True, Decimal("0.50")),
        CutRateInfo("Corte 2 (Pagado)", 2, True, Decimal("0.50")),
        CutRateInfo(
            "Corte 3 (Pendiente)",
            3,
            False,
            Decimal("0.55"),
            fecha_inicio=date(2026, 12, 4),
            fecha_cierre=None,
        ),
    ]
    summaries = summarize_cuts([], cuts)
    assert len(summaries) == 3
    assert summaries[2].corte == "Corte 3 (Pendiente)"
    assert summaries[2].tasa == Decimal("0.55")
    assert summaries[2].registros == 0
    assert summaries[2].fecha_inicio == date(2026, 12, 4)
    assert summaries[2].fecha_cierre is None


def test_resolve_cut_dates_historical_migration_and_split_day(
    legacy_workbook_path: Path,
) -> None:
    txs, _ = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    raw_cuts = [
        CutRateInfo("Corte 1 (Pagado)", 1, True, Decimal("0.50")),
        CutRateInfo("Corte 2 (Pendiente)", 2, False, Decimal("0.50")),
    ]
    resolved = resolve_cut_dates(raw_cuts, txs)
    assert resolved[0].fecha_inicio == date(2026, 11, 2)
    assert resolved[0].fecha_cierre == date(2026, 11, 28)
    assert resolved[1].fecha_inicio == date(2026, 11, 28)
    assert resolved[1].fecha_cierre is None

    # First cut pending without previous cut derives fecha_inicio from its own min(fecha)
    first_pending_txs = [
        StoredTransaction(
            row_number=2,
            fecha=date(2026, 12, 3),
            estado=TransactionStatus.APPROVED,
            tipo="Survey",
            detalles="Survey Completion",
            puntos=100,
            retiro_usd=None,
            corte="Corte 1 (Pendiente)",
        )
    ]
    first_resolved = resolve_cut_dates(
        [CutRateInfo("Corte 1 (Pendiente)", 1, False, Decimal("0.55"))],
        first_pending_txs,
    )
    assert first_resolved[0].fecha_inicio == date(2026, 12, 3)
    assert first_resolved[0].fecha_cierre is None


def test_compute_cut_elapsed_days_and_projected_close_date(
    legacy_workbook_path: Path,
) -> None:
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    assert compute_projected_close_date(txs, "Corte 2 (Pendiente)") == date(2026, 12, 4)
    with pytest.raises(ValueError, match="0 transacciones"):
        compute_projected_close_date(txs, "Corte 3 (Pendiente)")

    assert compute_cut_elapsed_days(None, None, reference_date=date(2026, 12, 9)) is None
    assert compute_cut_elapsed_days(date(2026, 11, 28), date(2026, 12, 4)) == 7
    assert (
        compute_cut_elapsed_days(
            date(2026, 11, 28),
            None,
            last_tx_date=date(2026, 12, 4),
            reference_date=date(2026, 12, 9),
        )
        == 12
    )
    # Clock skew guard: reference_date earlier than last_tx_date uses last_tx_date
    assert (
        compute_cut_elapsed_days(
            date(2026, 11, 28),
            None,
            last_tx_date=date(2026, 12, 4),
            reference_date=date(2026, 12, 1),
        )
        == 7
    )

    summaries = summarize_cuts(txs, cuts)
    assert summaries[1].fecha_inicio == date(2026, 11, 28)
    assert summaries[1].fecha_cierre is None
    alert = evaluate_threshold_alert(summaries[1], Decimal("100.00"))
    assert alert.fecha_inicio == date(2026, 11, 28)
    assert alert.fecha_cierre is None


def test_worker_daily_report_active_day_with_net_zero_points() -> None:
    txs = [
        StoredTransaction(
            row_number=2,
            fecha=date(2026, 12, 1),
            estado=TransactionStatus.APPROVED,
            tipo="Survey",
            detalles="Survey Completion",
            puntos=68,
            retiro_usd=None,
            corte="Corte 3 (Pendiente)",
        ),
        StoredTransaction(
            row_number=3,
            fecha=date(2026, 12, 1),
            estado=TransactionStatus.REJECTED_REVERSAL,
            tipo="Survey",
            detalles="Survey Completion - Taken On Dec 1",
            puntos=68,
            retiro_usd=None,
            corte="Corte 3 (Pendiente)",
        ),
    ]
    cuts = [
        CutRateInfo(
            "Corte 3 (Pendiente)",
            3,
            False,
            Decimal("0.55"),
            fecha_inicio=date(2026, 11, 30),
            fecha_cierre=None,
        )
    ]
    spec = resolve_date_filter(cut_rates=cuts)
    report = build_worker_daily_report(txs, spec, reference_date=date(2026, 12, 2))

    assert [(r.fecha, r.has_activity, r.total_base_pts) for r in report.rows] == [
        (date(2026, 11, 30), False, 0),
        (date(2026, 12, 1), True, 0),
        (date(2026, 12, 2), False, 0),
    ]
    assert report.total_days == 3
    assert report.active_days == 1
    assert report.is_continuous is True
