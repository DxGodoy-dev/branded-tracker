"""Accounting classification, historical commission rates, conciliation, and $100 alerts."""

from __future__ import annotations

import re
from collections import Counter
from collections.abc import Sequence
from datetime import date
from decimal import ROUND_HALF_UP, Decimal

from branded_tracker.models import (
    FOUR_PLACES,
    LEGACY_CUT_RATE,
    POINTS_PER_USD,
    TWO_PLACES,
    AlertEvaluation,
    BalanceConciliation,
    Category,
    CutRateInfo,
    CutSummary,
    DailyBreakdown,
    ParsedRecord,
    RejectionSuggestion,
    StoredTransaction,
    TransactionStatus,
    WorkerImpact,
)
from branded_tracker.parser import infer_taken_on_date

_CUT_LABEL_RE = re.compile(r"^Corte\s+(\d+)\s*\((Pagado|Pendiente)\)$", re.IGNORECASE)
_TAKEN_ON_EXTRACT_RE = re.compile(
    r"Taken\s+On\s+([A-Za-z]{3,9}\.?\s+\d{1,2}(?:st|nd|rd|th)?(?:,?\s+\d{4})?)\s*$",
    re.IGNORECASE,
)


def parse_cut_label(corte: str) -> tuple[int, bool]:
    """Parse 'Corte N (Pagado|Pendiente)' into (numero, pagado)."""
    cleaned = " ".join(corte.strip().split())
    match = _CUT_LABEL_RE.match(cleaned)
    if match is None:
        msg = f"Formato de etiqueta de corte inválido: {corte!r}"
        raise ValueError(msg)
    numero = int(match.group(1))
    pagado = match.group(2).lower() == "pagado"
    return numero, pagado


def format_cut_label(numero: int, pagado: bool) -> str:
    """Format canonical cut label 'Corte N (Pagado|Pendiente)'."""
    state = "Pagado" if pagado else "Pendiente"
    return f"Corte {numero} ({state})"


def resolve_cut_rate(
    corte_num: int,
    existing_rate: Decimal | None,
    default_new_rate: Decimal,
) -> Decimal:
    """Resolve commission rate preserving Cortes 1 & 2 at 50% and >= 3 at default_new_rate."""
    if existing_rate is not None:
        return existing_rate
    if corte_num <= 2:
        return LEGACY_CUT_RATE
    return default_new_rate


def classify_transaction(
    estado: TransactionStatus,
    tipo: str,
) -> tuple[Category, WorkerImpact]:
    """Classify transaction into Category and WorkerImpact mirroring Excel G & H formulas."""
    if estado == TransactionStatus.REJECTED_REVERSAL:
        return Category.REVERSAL, WorkerImpact.REVERSAL
    if estado == TransactionStatus.REJECTED_NO_CREDIT:
        return Category.REJECTED_NO_CREDIT, WorkerImpact.NO

    normalized_type = tipo.strip()
    if normalized_type == "Withdrawal":
        category = Category.WITHDRAWAL
    elif normalized_type in ("Elite Badge Bonus", "Elite Survey Bonus", "Leaderboard"):
        category = Category.BONUS_RANKING
    elif normalized_type == "Survey":
        category = Category.SURVEY
    elif normalized_type in ("Gift", "Survey OQ"):
        category = Category.DISQUALIFIED
    elif normalized_type in ("Profile Survey", "Poll", "Quick Question"):
        category = Category.PROFILE_POLL_QUICK
    else:
        category = Category.OTHER

    if estado != TransactionStatus.APPROVED or category in (
        Category.WITHDRAWAL,
        Category.BONUS_RANKING,
    ):
        impact = WorkerImpact.NO
    else:
        impact = WorkerImpact.YES

    return category, impact


def compute_worker_points(impact: WorkerImpact, puntos: int | None) -> int:
    """Mirror Transacciones!I formula (=IF(H='Sí',E,IF(H='Reversión',-E,0)))."""
    pts = puntos or 0
    if impact == WorkerImpact.YES:
        return pts
    if impact == WorkerImpact.REVERSAL:
        return -pts
    return 0


def compute_row_commission(worker_points: int, rate: Decimal) -> Decimal:
    """Compute exact unrounded row commission in USD using Decimal."""
    return (Decimal(worker_points) / POINTS_PER_USD) * rate


def _extract_taken_on_from_details(detalles: str, tx_date: date) -> date | None:
    match = _TAKEN_ON_EXTRACT_RE.search(detalles)
    if match is None:
        return None
    try:
        return infer_taken_on_date(match.group(1), tx_date)
    except ValueError:
        return None


def suggest_rejection_status(
    record: ParsedRecord,
    existing: Sequence[StoredTransaction],
    batch_approved: Sequence[ParsedRecord],
) -> RejectionSuggestion:
    """Search historical and batch Approved Surveys on Taken On date to classify a rejection."""
    taken_date = record.taken_on_date or _extract_taken_on_from_details(
        record.detalles, record.fecha
    )
    if taken_date is None or record.puntos is None:
        return RejectionSuggestion(
            record=record,
            suggested_status=TransactionStatus.REJECTED_NO_CREDIT,
            matched_row=None,
            reason=(
                "No se identificó fecha 'Taken On' o puntos válidos "
                "para asociar una encuesta previa."
            ),
        )

    target_pts = record.puntos
    matched_candidates: list[StoredTransaction | ParsedRecord] = []

    for tx in existing:
        if (
            tx.estado == TransactionStatus.APPROVED
            and tx.tipo == "Survey"
            and tx.fecha == taken_date
            and tx.puntos == target_pts
        ):
            matched_candidates.append(tx)

    for rec in batch_approved:
        if (
            rec.estado == TransactionStatus.APPROVED
            and rec.tipo == "Survey"
            and rec.fecha == taken_date
            and rec.puntos == target_pts
        ):
            matched_candidates.append(rec)

    prior_reversals = 0
    for tx in existing:
        if tx.estado == TransactionStatus.REJECTED_REVERSAL and tx.puntos == target_pts:
            prev_taken = _extract_taken_on_from_details(tx.detalles, tx.fecha)
            if prev_taken == taken_date:
                prior_reversals += 1

    for rec in batch_approved:
        if rec.estado == TransactionStatus.REJECTED_REVERSAL and rec.puntos == target_pts:
            prev_taken = rec.taken_on_date or _extract_taken_on_from_details(
                rec.detalles, rec.fecha
            )
            if prev_taken == taken_date:
                prior_reversals += 1

    if len(matched_candidates) > prior_reversals:
        matched_item = matched_candidates[prior_reversals]
        return RejectionSuggestion(
            record=record,
            suggested_status=TransactionStatus.REJECTED_REVERSAL,
            matched_row=matched_item,
            reason=(
                f"Se halló Survey Approved de {target_pts} pts el {taken_date.isoformat()} "
                "acreditada previamente (corresponde descontar puntos)."
            ),
        )

    return RejectionSuggestion(
        record=record,
        suggested_status=TransactionStatus.REJECTED_NO_CREDIT,
        matched_row=None,
        reason=(
            f"No existe Survey Approved disponible de {target_pts} pts el "
            f"{taken_date.isoformat()} (rechazo inmediato sin crédito previo)."
        ),
    )


def build_daily_breakdowns(
    transactions: Sequence[StoredTransaction],
    cut_rates: Sequence[CutRateInfo],
) -> list[DailyBreakdown]:
    """Build ordered daily summaries keyed by unique (fecha, corte) pairs."""
    rate_by_corte: dict[str, Decimal] = {c.corte: c.tasa for c in cut_rates}
    order_by_corte: dict[str, int] = {c.corte: c.numero for c in cut_rates}

    grouped: dict[tuple[date, str], list[StoredTransaction]] = {}
    for tx in transactions:
        grouped.setdefault((tx.fecha, tx.corte), []).append(tx)

    def _sort_key(pair: tuple[date, str]) -> tuple[date, int, str]:
        dt, corte = pair
        if corte in order_by_corte:
            num = order_by_corte[corte]
        else:
            try:
                num, _ = parse_cut_label(corte)
            except ValueError:
                num = 9999
        return (dt, num, corte)

    breakdowns: list[DailyBreakdown] = []
    for dt, corte in sorted(grouped.keys(), key=_sort_key):
        day_txs = grouped[(dt, corte)]
        rate = rate_by_corte.get(corte, LEGACY_CUT_RATE)

        cant_encuestas = 0
        pts_encuestas = 0
        cant_no_calif = 0
        pts_no_calif = 0
        pts_perfil = 0
        reversiones_pts = 0
        base_pts = 0
        comision_usd = Decimal("0")
        bonos_pts = 0
        rechazadas_sc_pts = 0
        aprobado_pts = 0
        retiros_usd = Decimal("0")

        for tx in day_txs:
            cat, impact = classify_transaction(tx.estado, tx.tipo)
            w_pts = compute_worker_points(impact, tx.puntos)
            pts = tx.puntos or 0

            if cat == Category.SURVEY:
                cant_encuestas += 1
                pts_encuestas += pts
            elif cat == Category.DISQUALIFIED:
                cant_no_calif += 1
                pts_no_calif += pts
            elif cat == Category.PROFILE_POLL_QUICK:
                pts_perfil += pts
            elif cat == Category.BONUS_RANKING:
                bonos_pts += pts
            elif cat == Category.REJECTED_NO_CREDIT:
                rechazadas_sc_pts += pts

            if impact == WorkerImpact.REVERSAL:
                reversiones_pts += w_pts

            if tx.estado == TransactionStatus.APPROVED:
                aprobado_pts += pts

            base_pts += w_pts
            comision_usd += compute_row_commission(w_pts, rate)
            retiros_usd += tx.retiro_usd or Decimal("0")

        breakdowns.append(
            DailyBreakdown(
                fecha=dt,
                corte=corte,
                cant_encuestas=cant_encuestas,
                pts_encuestas=pts_encuestas,
                cant_no_calif=cant_no_calif,
                pts_no_calif=pts_no_calif,
                pts_perfil_poll_quick=pts_perfil,
                reversiones_pts=reversiones_pts,
                total_base_trabajador_pts=base_pts,
                comision_dia_usd=comision_usd,
                bonos_pts=bonos_pts,
                rechazadas_sin_credito_pts=rechazadas_sc_pts,
                total_aprobado_pts=aprobado_pts,
                retiros_dia_usd=retiros_usd,
            )
        )

    return breakdowns


def summarize_cuts(
    transactions: Sequence[StoredTransaction],
    cut_rates: Sequence[CutRateInfo],
) -> list[CutSummary]:
    """Compute per-cut accounting summaries preserving empty newly opened cuts."""
    txs_by_corte: dict[str, list[StoredTransaction]] = {}
    for tx in transactions:
        txs_by_corte.setdefault(tx.corte, []).append(tx)

    ordered_cuts = list(cut_rates)
    known_names = {c.corte for c in ordered_cuts}
    for tx_corte in txs_by_corte:
        if tx_corte not in known_names:
            try:
                num, pagado = parse_cut_label(tx_corte)
            except ValueError:
                num, pagado = len(ordered_cuts) + 1, False
            ordered_cuts.append(
                CutRateInfo(
                    corte=tx_corte,
                    numero=num,
                    pagado=pagado,
                    tasa=resolve_cut_rate(num, None, LEGACY_CUT_RATE),
                )
            )
            known_names.add(tx_corte)

    summaries: list[CutSummary] = []
    for cut in ordered_cuts:
        cut_txs = txs_by_corte.get(cut.corte, [])
        registros = len(cut_txs)
        pts_aprobados_brutos = 0
        reversiones_pts = 0
        bonos_pts = 0
        rechazadas_sc_pts = 0
        base_trabajador_pts = 0
        pago_real_usd = Decimal("0")
        retiros_usd = Decimal("0")

        for tx in cut_txs:
            cat, impact = classify_transaction(tx.estado, tx.tipo)
            w_pts = compute_worker_points(impact, tx.puntos)
            pts = tx.puntos or 0

            if tx.estado == TransactionStatus.APPROVED:
                pts_aprobados_brutos += pts
            if impact == WorkerImpact.REVERSAL:
                reversiones_pts += w_pts
            if cat == Category.BONUS_RANKING:
                bonos_pts += pts
            elif cat == Category.REJECTED_NO_CREDIT:
                rechazadas_sc_pts += pts

            base_trabajador_pts += w_pts
            pago_real_usd += tx.pago_corte_usd or Decimal("0")
            retiros_usd += tx.retiro_usd or Decimal("0")

        produccion_neta_pts = pts_aprobados_brutos + reversiones_pts
        produccion_neta_usd = Decimal(produccion_neta_pts) / POINTS_PER_USD
        comision_calculada_usd = (Decimal(base_trabajador_pts) / POINTS_PER_USD) * cut.tasa

        if pago_real_usd > Decimal("0"):
            bono_motivacional_usd = pago_real_usd - comision_calculada_usd
            saldo_pendiente_usd = Decimal("0")
            costo_trabajador = pago_real_usd
        else:
            bono_motivacional_usd = Decimal("0")
            saldo_pendiente_usd = comision_calculada_usd
            costo_trabajador = comision_calculada_usd

        ganancia_neta_propia_usd = produccion_neta_usd - costo_trabajador

        summaries.append(
            CutSummary(
                corte=cut.corte,
                tasa=cut.tasa,
                registros=registros,
                pts_aprobados_brutos=pts_aprobados_brutos,
                reversiones_pts=reversiones_pts,
                produccion_neta_pts=produccion_neta_pts,
                produccion_neta_usd=produccion_neta_usd,
                bonos_pts=bonos_pts,
                rechazadas_sin_credito_pts=rechazadas_sc_pts,
                base_neta_trabajador_pts=base_trabajador_pts,
                comision_calculada_usd=comision_calculada_usd,
                pago_real_usd=pago_real_usd,
                bono_motivacional_usd=bono_motivacional_usd,
                saldo_pendiente_usd=saldo_pendiente_usd,
                retiros_usd=retiros_usd,
                ganancia_neta_propia_usd=ganancia_neta_propia_usd,
            )
        )

    return summaries


def compute_conciliation(summaries: Sequence[CutSummary]) -> BalanceConciliation:
    """Compute accumulated theoretical Branded Surveys balance in points and USD."""
    prod_neta_pts = sum(s.produccion_neta_pts for s in summaries)
    total_retiros_usd = sum((s.retiros_usd for s in summaries), Decimal("0"))
    retiros_pts = -int(
        (total_retiros_usd * POINTS_PER_USD).to_integral_value(rounding=ROUND_HALF_UP)
    )
    saldo_pts = prod_neta_pts + retiros_pts
    saldo_usd = (Decimal(saldo_pts) / POINTS_PER_USD).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
    bonos_motiv_usd = sum((s.bono_motivacional_usd for s in summaries), Decimal("0"))

    return BalanceConciliation(
        produccion_neta_acumulada_pts=prod_neta_pts,
        retiros_realizados_pts=retiros_pts,
        saldo_teorico_pts=saldo_pts,
        saldo_teorico_usd=saldo_usd,
        bonos_motivacionales_usd=bonos_motiv_usd,
    )


def evaluate_threshold_alert(
    pending_summary: CutSummary,
    threshold_usd: Decimal,
) -> AlertEvaluation:
    """Evaluate primary worker goal (>= $100 USD) and secondary total production notice."""
    threshold_pts = int((threshold_usd * POINTS_PER_USD).to_integral_value(rounding=ROUND_HALF_UP))
    base_pts = pending_summary.base_neta_trabajador_pts
    base_usd = Decimal(base_pts) / POINTS_PER_USD
    prod_pts = pending_summary.produccion_neta_pts
    prod_usd = pending_summary.produccion_neta_usd

    raw_ratio = base_usd / threshold_usd if threshold_usd > Decimal("0") else Decimal("0")
    progress_ratio = max(Decimal("0"), raw_ratio.quantize(FOUR_PLACES, rounding=ROUND_HALF_UP))

    worker_reached = base_pts >= threshold_pts
    total_only_reached = (not worker_reached) and (prod_pts >= threshold_pts)

    return AlertEvaluation(
        corte=pending_summary.corte,
        tasa=pending_summary.tasa,
        threshold_usd=threshold_usd,
        threshold_pts=threshold_pts,
        base_trabajador_pts=base_pts,
        base_trabajador_usd=base_usd,
        comision_acumulada_usd=pending_summary.comision_calculada_usd,
        produccion_total_pts=prod_pts,
        produccion_total_usd=prod_usd,
        progress_ratio=progress_ratio,
        worker_goal_reached=worker_reached,
        total_only_reached=total_only_reached,
    )


def compute_disqualification_metrics(
    transactions: Sequence[StoredTransaction],
) -> tuple[int, int, Decimal]:
    """Return (total_surveys, total_disqualified, disqualification_rate_pct)."""
    counts: Counter[Category] = Counter()
    for tx in transactions:
        cat, _ = classify_transaction(tx.estado, tx.tipo)
        counts[cat] += 1

    surveys = counts[Category.SURVEY]
    disq = counts[Category.DISQUALIFIED]
    attempts = surveys + disq
    if attempts == 0:
        return 0, 0, Decimal("0.00")
    pct = (Decimal(disq) * Decimal("100") / Decimal(attempts)).quantize(
        TWO_PLACES, rounding=ROUND_HALF_UP
    )
    return surveys, disq, pct
