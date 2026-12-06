"""Unit tests for rules.py: Decimal accounting, Rejected suggestion, rates, and $100 alerts."""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

from branded_tracker.excel_repo import load_workbook_state
from branded_tracker.models import CutRateInfo, CutSummary, ParsedRecord, TransactionStatus
from branded_tracker.rules import (
    compute_conciliation,
    evaluate_threshold_alert,
    resolve_cut_rate,
    suggest_rejection_status,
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


def test_assisted_rejection_suggestion_reversal_vs_no_credit(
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
    sug_rev = suggest_rejection_status(rec_match, history_before_nov30, [])
    assert sug_rev.suggested_status == TransactionStatus.REJECTED_REVERSAL
    assert sug_rev.matched_row is not None

    # Second 68-pt rejection for Nov 26 has no remaining unreversed credit
    sug_already_used = suggest_rejection_status(rec_match, txs, [])
    assert sug_already_used.suggested_status == TransactionStatus.REJECTED_NO_CREDIT

    # Taken On Nov 3 for 69 pts never existed as Approved -> Sin crédito
    rec_no_credit = ParsedRecord(
        fecha=date(2026, 11, 16),
        estado=TransactionStatus.REJECTED_PENDING,
        tipo="Survey",
        detalles="Survey Completion - Survey for you! - Taken On Nov 3",
        puntos=69,
        retiro_usd=None,
        taken_on_date=date(2026, 11, 3),
    )
    sug_nc = suggest_rejection_status(rec_no_credit, history_before_nov30, [])
    assert sug_nc.suggested_status == TransactionStatus.REJECTED_NO_CREDIT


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
        CutRateInfo("Corte 3 (Pendiente)", 3, False, Decimal("0.55")),
    ]
    summaries = summarize_cuts([], cuts)
    assert len(summaries) == 3
    assert summaries[2].corte == "Corte 3 (Pendiente)"
    assert summaries[2].tasa == Decimal("0.55")
    assert summaries[2].registros == 0
