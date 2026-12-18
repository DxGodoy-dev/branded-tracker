"""Accounting classification, historical commission rates, conciliation, and $100 alerts."""

from __future__ import annotations

import calendar
import re
from collections import Counter, deque
from collections.abc import Sequence
from dataclasses import replace
from datetime import date, timedelta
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
    DateFilterMode,
    DateFilterSpec,
    DateGapWarning,
    DeduplicationResult,
    ParsedRecord,
    RejectionResolution,
    StoredTransaction,
    TransactionStatus,
    WeekOption,
    WorkerDailyReport,
    WorkerDailyRow,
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


def resolve_cut_dates(
    cuts: Sequence[CutRateInfo],
    transactions: Sequence[StoredTransaction],
) -> list[CutRateInfo]:
    """Derive and normalize Fecha Inicio / Fecha Cierre for all cuts without data loss."""
    min_by_corte: dict[str, date] = {}
    max_by_corte: dict[str, date] = {}
    for tx in transactions:
        prev_min = min_by_corte.get(tx.corte)
        if prev_min is None or tx.fecha < prev_min:
            min_by_corte[tx.corte] = tx.fecha
        prev_max = max_by_corte.get(tx.corte)
        if prev_max is None or tx.fecha > prev_max:
            max_by_corte[tx.corte] = tx.fecha

    ordered = sorted(cuts, key=lambda c: c.numero)
    resolved: list[CutRateInfo] = []
    prev_close_date: date | None = None

    for cut in ordered:
        tx_min = min_by_corte.get(cut.corte)
        tx_max = max_by_corte.get(cut.corte)

        if cut.pagado:
            f_inicio = (
                cut.fecha_inicio
                if cut.fecha_inicio is not None
                else (tx_min if tx_min is not None else prev_close_date)
            )
            f_cierre = (
                cut.fecha_cierre
                if cut.fecha_cierre is not None
                else (tx_max if tx_max is not None else f_inicio)
            )
            prev_close_date = f_cierre
        else:
            f_inicio = (
                cut.fecha_inicio
                if cut.fecha_inicio is not None
                else (prev_close_date if prev_close_date is not None else tx_min)
            )
            f_cierre = None
            prev_close_date = None

        resolved.append(replace(cut, fecha_inicio=f_inicio, fecha_cierre=f_cierre))

    return resolved


def compute_projected_close_date(
    transactions: Sequence[StoredTransaction],
    target_corte: str,
) -> date:
    """Compute default close date as max(fecha) of transactions belonging to target_corte."""
    cut_dates = [tx.fecha for tx in transactions if tx.corte == target_corte]
    if not cut_dates:
        msg = (
            f"El corte {target_corte!r} tiene 0 transacciones registradas; "
            "no se puede proyectar fecha de cierre."
        )
        raise ValueError(msg)
    return max(cut_dates)


def compute_cut_elapsed_days(
    fecha_inicio: date | None,
    fecha_cierre: date | None,
    *,
    last_tx_date: date | None = None,
    reference_date: date | None = None,
) -> int | None:
    """Return inclusive calendar day count for a cut, guarding against clock skew."""
    if fecha_inicio is None:
        return None
    if fecha_cierre is not None:
        return max(1, (fecha_cierre - fecha_inicio).days + 1)

    today = reference_date if reference_date is not None else date.today()
    end_candidates = [today, fecha_inicio]
    if last_tx_date is not None:
        end_candidates.append(last_tx_date)
    end_ref = max(end_candidates)
    return (end_ref - fecha_inicio).days + 1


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


def classify_rejected_records(
    candidates: Sequence[ParsedRecord],
    existing: Sequence[StoredTransaction],
) -> tuple[list[ParsedRecord], list[RejectionResolution]]:
    """Automatically classify REJECTED_PENDING records 1-to-1 with anti-double-reversal guard."""
    pool: dict[tuple[date, int], deque[StoredTransaction | ParsedRecord]] = {}
    total_approved: Counter[tuple[date, int]] = Counter()

    for tx in existing:
        if (
            tx.estado == TransactionStatus.APPROVED
            and tx.tipo.strip() == "Survey"
            and tx.puntos is not None
        ):
            key = (tx.fecha, tx.puntos)
            pool.setdefault(key, deque()).append(tx)
            total_approved[key] += 1

    for rec in candidates:
        if (
            rec.estado == TransactionStatus.APPROVED
            and rec.tipo.strip() == "Survey"
            and rec.puntos is not None
        ):
            key = (rec.fecha, rec.puntos)
            pool.setdefault(key, deque()).append(rec)
            total_approved[key] += 1

    for tx in existing:
        if tx.estado == TransactionStatus.REJECTED_REVERSAL and tx.puntos is not None:
            prev_taken = _extract_taken_on_from_details(tx.detalles, tx.fecha)
            if prev_taken is not None:
                bucket = pool.get((prev_taken, tx.puntos))
                if bucket:
                    bucket.popleft()

    for rec in candidates:
        if rec.estado == TransactionStatus.REJECTED_REVERSAL and rec.puntos is not None:
            prev_taken = rec.taken_on_date or _extract_taken_on_from_details(
                rec.detalles, rec.fecha
            )
            if prev_taken is not None:
                bucket = pool.get((prev_taken, rec.puntos))
                if bucket:
                    bucket.popleft()

    resolved_records: list[ParsedRecord] = []
    resolutions: list[RejectionResolution] = []

    for rec in candidates:
        if rec.estado != TransactionStatus.REJECTED_PENDING:
            resolved_records.append(rec)
            continue

        taken_date = rec.taken_on_date or _extract_taken_on_from_details(rec.detalles, rec.fecha)
        if taken_date is None or rec.puntos is None:
            updated = rec.with_status(TransactionStatus.REJECTED_NO_CREDIT)
            resolved_records.append(updated)
            resolutions.append(
                RejectionResolution(
                    record=updated,
                    resolved_status=TransactionStatus.REJECTED_NO_CREDIT,
                    taken_on_date=taken_date,
                    matched_row=None,
                    match_source=None,
                    reason=(
                        "No se identificó fecha 'Taken On' o puntos válidos "
                        "para asociar una encuesta previa."
                    ),
                )
            )
            continue

        key = (taken_date, rec.puntos)
        bucket = pool.get(key)
        if bucket:
            matched_item = bucket.popleft()
            if isinstance(matched_item, StoredTransaction):
                match_source = f"Excel fila {matched_item.row_number} ({matched_item.corte})"
            else:
                match_source = f"Lote actual (Survey Approved del {matched_item.fecha.isoformat()})"
            updated = rec.with_status(TransactionStatus.REJECTED_REVERSAL)
            resolved_records.append(updated)
            resolutions.append(
                RejectionResolution(
                    record=updated,
                    resolved_status=TransactionStatus.REJECTED_REVERSAL,
                    taken_on_date=taken_date,
                    matched_row=matched_item,
                    match_source=match_source,
                    reason=(
                        f"Survey Approved de {rec.puntos} pts el {taken_date.isoformat()} "
                        f"acreditada en {match_source} (descuento automático aplicado)."
                    ),
                )
            )
            continue

        updated = rec.with_status(TransactionStatus.REJECTED_NO_CREDIT)
        if total_approved[key] > 0:
            reason = (
                f"Las encuestas Approved coincidentes de {rec.puntos} pts del "
                f"{taken_date.isoformat()} ya fueron revertidas previamente "
                "(guarda anti doble-reversión)."
            )
        else:
            reason = (
                f"Sin crédito previo disponible (no existe Survey Approved de "
                f"{rec.puntos} pts el {taken_date.isoformat()})."
            )
        resolved_records.append(updated)
        resolutions.append(
            RejectionResolution(
                record=updated,
                resolved_status=TransactionStatus.REJECTED_NO_CREDIT,
                taken_on_date=taken_date,
                matched_row=None,
                match_source=None,
                reason=reason,
            )
        )

    return resolved_records, resolutions


def detect_date_gap(
    existing: Sequence[StoredTransaction],
    dedup_result: DeduplicationResult,
    new_records: Sequence[ParsedRecord] | None = None,
) -> DateGapWarning | None:
    """Detect missing calendar days (> 1 day jump) when no contiguous tail anchor matched."""
    if not existing:
        return None
    effective_new = dedup_result.new_records if new_records is None else new_records
    if not effective_new:
        return None
    if dedup_result.anchor_matched:
        return None

    last_excel_date = max(tx.fecha for tx in existing)
    first_new_date = min(rec.fecha for rec in effective_new)
    delta_days = (first_new_date - last_excel_date).days
    if delta_days <= 1:
        return None

    return DateGapWarning(
        last_excel_date=last_excel_date,
        first_new_date=first_new_date,
        missing_start=last_excel_date + timedelta(days=1),
        missing_end=first_new_date - timedelta(days=1),
        missing_days=delta_days - 1,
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

    ordered_cuts = resolve_cut_dates(ordered_cuts, transactions)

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
                fecha_inicio=cut.fecha_inicio,
                fecha_cierre=cut.fecha_cierre,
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
        fecha_inicio=pending_summary.fecha_inicio,
        fecha_cierre=pending_summary.fecha_cierre,
    )


_ISO_DAY_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_ISO_WEEK_RE = re.compile(r"^(\d{4})-[Ww](\d{1,2})$")
_ISO_MONTH_RE = re.compile(r"^(\d{4})-(\d{2})$")
_RELATIVE_WEEK_RE = re.compile(r"^(?:0|-[1-9]\d*)$")
_INVALID_INT_WEEK_RE = re.compile(r"^(?:\+?\d+|-0+)$")
_SLUG_UNSAFE_RE = re.compile(r"[^a-z0-9_-]+")
_SLUG_MULTI_UNDER_RE = re.compile(r"_+")
_SPANISH_MONTH_ABBR: tuple[str, ...] = (
    "ene",
    "feb",
    "mar",
    "abr",
    "may",
    "jun",
    "jul",
    "ago",
    "sep",
    "oct",
    "nov",
    "dic",
)


def _sanitize_slug(value: str) -> str:
    """Normalize a filter label into a safe filename slug containing only [a-z0-9_-]."""
    lowered = value.strip().lower()
    replaced = _SLUG_UNSAFE_RE.sub("_", lowered)
    collapsed = _SLUG_MULTI_UNDER_RE.sub("_", replaced).strip("_-")
    return collapsed or "filtro"


def _calc_disqualification_pct(cant_encuestas: int, cant_no_calif: int) -> Decimal:
    """Compute disqualification percentage safely guarding against zero attempts."""
    attempts = cant_encuestas + cant_no_calif
    if attempts == 0:
        return Decimal("0.00")
    return (Decimal(cant_no_calif) * Decimal("100") / Decimal(attempts)).quantize(
        TWO_PLACES, rounding=ROUND_HALF_UP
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
    return surveys, disq, _calc_disqualification_pct(surveys, disq)


def _parse_day_arg(raw: str, today: date) -> date:
    """Parse 'hoy', 'ayer', or strict YYYY-MM-DD date string."""
    cleaned = raw.strip()
    lowered = cleaned.lower()
    if lowered == "hoy":
        return today
    if lowered == "ayer":
        return today - timedelta(days=1)
    if not _ISO_DAY_RE.match(cleaned):
        msg = f"Fecha inválida: {raw!r}. Use formato YYYY-MM-DD, 'hoy' o 'ayer'."
        raise ValueError(msg)
    try:
        return date.fromisoformat(cleaned)
    except ValueError as exc:
        msg = f"Fecha de calendario inexistente: {raw!r}."
        raise ValueError(msg) from exc


def _resolve_week_bounds(raw: str, today: date) -> tuple[int, int, date, date]:
    """Parse 0, -N, 'actual', 'anterior', YYYY-Www, or YYYY-MM-DD into ISO bounds."""
    cleaned = raw.strip()
    lowered = cleaned.lower()
    if lowered in ("actual", "0"):
        iso_year, iso_week, _ = today.isocalendar()
    elif lowered == "anterior":
        iso_year, iso_week, _ = (today - timedelta(days=7)).isocalendar()
    elif _RELATIVE_WEEK_RE.match(cleaned):
        offset = int(cleaned)
        try:
            target_dt = today + timedelta(weeks=offset)
        except OverflowError as exc:
            msg = f"Desplazamiento de semana fuera de rango de calendario: {raw!r}."
            raise ValueError(msg) from exc
        iso_year, iso_week, _ = target_dt.isocalendar()
    elif _INVALID_INT_WEEK_RE.match(cleaned):
        msg = (
            f"Índice de semana inválido: {raw!r}. Use 0 (semana actual), "
            "-1 (semana pasada), -2, ...; o ejecute 'branded diario --elegir-semana' "
            "(o '-S') para elegir desde el menú numerado."
        )
        raise ValueError(msg)
    elif (week_match := _ISO_WEEK_RE.match(cleaned)) is not None:
        iso_year = int(week_match.group(1))
        iso_week = int(week_match.group(2))
    elif _ISO_DAY_RE.match(cleaned):
        try:
            dt = date.fromisoformat(cleaned)
        except ValueError as exc:
            msg = f"Fecha inválida para semana: {raw!r}."
            raise ValueError(msg) from exc
        iso_year, iso_week, _ = dt.isocalendar()
    else:
        msg = (
            f"Semana inválida: {raw!r}. Use 0, -1, -2, ..., YYYY-Www (ej. 2026-W49), "
            "'actual', 'anterior', una fecha YYYY-MM-DD o '--elegir-semana' ('-S')."
        )
        raise ValueError(msg)

    try:
        monday = date.fromisocalendar(iso_year, iso_week, 1)
        sunday = date.fromisocalendar(iso_year, iso_week, 7)
    except ValueError as exc:
        msg = f"Semana ISO inválida: {raw!r} (verifique número de semana)."
        raise ValueError(msg) from exc

    return iso_year, iso_week, monday, sunday


def _format_spanish_week_range(monday: date, sunday: date) -> str:
    """Format Monday..Sunday range concisely in Spanish (e.g. 'Lun 30 nov -> Dom 06 dic 2026')."""
    m_mon = _SPANISH_MONTH_ABBR[monday.month - 1]
    m_sun = _SPANISH_MONTH_ABBR[sunday.month - 1]
    if monday.year == sunday.year:
        return f"Lun {monday.day:02d} {m_mon} -> Dom {sunday.day:02d} {m_sun} {sunday.year}"
    start_str = f"Lun {monday.day:02d} {m_mon} {monday.year}"
    end_str = f"Dom {sunday.day:02d} {m_sun} {sunday.year}"
    return f"{start_str} -> {end_str}"


def list_available_weeks(
    transactions: Sequence[StoredTransaction],
    *,
    reference_date: date | None = None,
) -> list[WeekOption]:
    """Return available ISO weeks ordered newest-first with worker-base metrics."""
    if not transactions:
        return []

    today = reference_date if reference_date is not None else date.today()
    cur_year, cur_week, _ = today.isocalendar()
    cur_monday = date.fromisocalendar(cur_year, cur_week, 1)

    week_keys: set[tuple[int, int]] = {(cur_year, cur_week)}
    active_dates: dict[tuple[int, int], set[date]] = {}
    worker_pts: dict[tuple[int, int], int] = {}

    for tx in transactions:
        tx_y, tx_w, _ = tx.fecha.isocalendar()
        key = (tx_y, tx_w)
        week_keys.add(key)

        _, impact = classify_transaction(tx.estado, tx.tipo)
        if impact == WorkerImpact.NO:
            continue

        active_dates.setdefault(key, set()).add(tx.fecha)
        worker_pts[key] = worker_pts.get(key, 0) + compute_worker_points(impact, tx.puntos)

    options: list[WeekOption] = []
    for index, (iso_year, iso_week) in enumerate(sorted(week_keys, reverse=True), start=1):
        monday = date.fromisocalendar(iso_year, iso_week, 1)
        sunday = date.fromisocalendar(iso_year, iso_week, 7)
        week_code = f"{iso_year:04d}-W{iso_week:02d}"
        relative_offset = (monday - cur_monday).days // 7
        if relative_offset == 0:
            relative_label = "Semana actual"
        elif relative_offset == -1:
            relative_label = "Semana pasada"
        elif relative_offset < -1:
            relative_label = f"Hace {abs(relative_offset)} semanas"
        else:
            relative_label = week_code

        pts = worker_pts.get((iso_year, iso_week), 0)
        equiv_usd = (Decimal(pts) / POINTS_PER_USD).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)

        options.append(
            WeekOption(
                index=index,
                iso_year=iso_year,
                iso_week=iso_week,
                week_code=week_code,
                monday=monday,
                sunday=sunday,
                relative_offset=relative_offset,
                relative_label=relative_label,
                range_label=_format_spanish_week_range(monday, sunday),
                active_days=len(active_dates.get((iso_year, iso_week), ())),
                base_trabajador_pts=pts,
                equivalente_usd=equiv_usd,
            )
        )

    return options


def _resolve_month_bounds(raw: str, today: date) -> tuple[int, int, date, date]:
    """Parse 'actual', 'anterior', or YYYY-MM into (year, month, first_day, last_day)."""
    cleaned = raw.strip()
    lowered = cleaned.lower()
    if lowered == "actual":
        year, month = today.year, today.month
    elif lowered == "anterior":
        if today.month == 1:
            year, month = today.year - 1, 12
        else:
            year, month = today.year, today.month - 1
    elif (month_match := _ISO_MONTH_RE.match(cleaned)) is not None:
        year = int(month_match.group(1))
        month = int(month_match.group(2))
        if month < 1 or month > 12:
            msg = f"Mes fuera de rango (01..12): {raw!r}."
            raise ValueError(msg)
    else:
        msg = f"Mes inválido: {raw!r}. Use formato YYYY-MM (ej. 2026-12), 'actual' o 'anterior'."
        raise ValueError(msg)

    _, last_day = calendar.monthrange(year, month)
    return year, month, date(year, month, 1), date(year, month, last_day)


def validate_exclusive_date_filters(
    *,
    dia: str | None = None,
    semana: str | None = None,
    elegir_semana: bool = False,
    mes: str | None = None,
    desde: str | None = None,
    hasta: str | None = None,
    todo: bool = False,
) -> None:
    """Validate that at most one mutually exclusive date filter group is active."""
    has_range = desde is not None or hasta is not None
    active_groups: list[str] = []
    if dia is not None:
        active_groups.append("--dia")
    if semana is not None:
        active_groups.append("--semana")
    if elegir_semana:
        active_groups.append("--elegir-semana")
    if mes is not None:
        active_groups.append("--mes")
    if has_range:
        active_groups.append("--desde/--hasta")
    if todo:
        active_groups.append("--todo")

    if len(active_groups) > 1:
        joined = ", ".join(active_groups)
        msg = f"Filtros mutuamente excluyentes: no combine {joined}."
        raise ValueError(msg)


def resolve_date_filter(
    *,
    dia: str | None = None,
    semana: str | None = None,
    elegir_semana: bool = False,
    mes: str | None = None,
    desde: str | None = None,
    hasta: str | None = None,
    todo: bool = False,
    include_empty_days: bool = False,
    cut_rates: Sequence[CutRateInfo] = (),
    reference_date: date | None = None,
) -> DateFilterSpec:
    """Resolve mutually exclusive CLI date filters or default to active pending cut."""
    today = reference_date if reference_date is not None else date.today()
    validate_exclusive_date_filters(
        dia=dia,
        semana=semana,
        elegir_semana=elegir_semana,
        mes=mes,
        desde=desde,
        hasta=hasta,
        todo=todo,
    )
    has_range = desde is not None or hasta is not None

    if dia is not None:
        target = _parse_day_arg(dia, today)
        iso_str = target.isoformat()
        return DateFilterSpec(
            mode=DateFilterMode.DAY,
            label=f"Día {iso_str}",
            slug=_sanitize_slug(f"dia_{iso_str}"),
            start_date=target,
            end_date=target,
            include_empty_days=include_empty_days,
        )

    if semana is not None:
        iso_year, iso_week, monday, sunday = _resolve_week_bounds(semana, today)
        week_code = f"{iso_year:04d}-W{iso_week:02d}"
        return DateFilterSpec(
            mode=DateFilterMode.WEEK,
            label=f"Semana ISO {week_code} ({monday.isoformat()} a {sunday.isoformat()}, Lun-Dom)",
            slug=_sanitize_slug(f"semana_{week_code}"),
            start_date=monday,
            end_date=sunday,
            include_empty_days=include_empty_days,
        )

    if mes is not None:
        year, month, first_dt, last_dt = _resolve_month_bounds(mes, today)
        month_code = f"{year:04d}-{month:02d}"
        return DateFilterSpec(
            mode=DateFilterMode.MONTH,
            label=f"Mes {month_code} ({first_dt.isoformat()} a {last_dt.isoformat()})",
            slug=_sanitize_slug(f"mes_{month_code}"),
            start_date=first_dt,
            end_date=last_dt,
            include_empty_days=include_empty_days,
        )

    if has_range:
        start_dt = _parse_day_arg(desde, today) if desde is not None else None
        end_dt = _parse_day_arg(hasta, today) if hasta is not None else None
        if start_dt is not None and end_dt is not None and start_dt > end_dt:
            msg = (
                f"Rango de fechas inválido: --desde ({start_dt.isoformat()}) "
                f"es posterior a --hasta ({end_dt.isoformat()})."
            )
            raise ValueError(msg)
        if start_dt is not None and end_dt is not None:
            label = f"Rango {start_dt.isoformat()} a {end_dt.isoformat()}"
            raw_slug = f"rango_{start_dt.isoformat()}_a_{end_dt.isoformat()}"
        elif start_dt is not None:
            label = f"Desde {start_dt.isoformat()}"
            raw_slug = f"rango_desde_{start_dt.isoformat()}"
        else:
            assert end_dt is not None
            label = f"Hasta {end_dt.isoformat()}"
            raw_slug = f"rango_hasta_{end_dt.isoformat()}"
        return DateFilterSpec(
            mode=DateFilterMode.RANGE,
            label=label,
            slug=_sanitize_slug(raw_slug),
            start_date=start_dt,
            end_date=end_dt,
            include_empty_days=include_empty_days,
        )

    if todo:
        return DateFilterSpec(
            mode=DateFilterMode.ALL,
            label="Historial completo (todos los cortes)",
            slug="todo_historial",
            include_empty_days=include_empty_days,
        )

    pending_cuts = [c for c in cut_rates if not c.pagado]
    if pending_cuts:
        active = pending_cuts[-1]
        label = (
            f"{active.corte} (desde {active.fecha_inicio.isoformat()}, por defecto)"
            if active.fecha_inicio is not None
            else f"{active.corte} (por defecto)"
        )
        return DateFilterSpec(
            mode=DateFilterMode.PENDING_CUT,
            label=label,
            slug=_sanitize_slug(active.corte),
            start_date=active.fecha_inicio,
            end_date=None,
            corte_name=active.corte,
            include_empty_days=True,
        )

    return DateFilterSpec(
        mode=DateFilterMode.ALL,
        label="Historial completo (sin corte pendiente activo)",
        slug="todo_historial",
        include_empty_days=include_empty_days,
    )


def _matches_filter(tx: StoredTransaction, spec: DateFilterSpec) -> bool:
    if spec.mode == DateFilterMode.PENDING_CUT:
        return spec.corte_name is None or tx.corte == spec.corte_name
    if spec.corte_name is not None and tx.corte != spec.corte_name:
        return False
    if spec.start_date is not None and tx.fecha < spec.start_date:
        return False
    return not (spec.end_date is not None and tx.fecha > spec.end_date)


def _resolve_continuous_dates(
    filter_spec: DateFilterSpec,
    grouped: dict[date, list[tuple[Category, WorkerImpact, int | None]]],
    cut_all_dates: Sequence[date],
    today: date,
) -> list[date]:
    """Build inclusive continuous calendar date sequence according to filter_spec."""
    if not filter_spec.include_empty_days:
        return sorted(grouped)

    if filter_spec.mode == DateFilterMode.PENDING_CUT:
        t_start = filter_spec.start_date
        if cut_all_dates:
            min_cut_dt = min(cut_all_dates)
            t_start = min(t_start, min_cut_dt) if t_start is not None else min_cut_dt
        if t_start is None:
            return []
        end_candidates = [today, t_start]
        if cut_all_dates:
            end_candidates.append(max(cut_all_dates))
        t_end = max(end_candidates)
        return [t_start + timedelta(days=i) for i in range((t_end - t_start).days + 1)]

    t_start_exp: date | None = None
    t_end_exp: date | None = None
    if filter_spec.start_date is not None and filter_spec.end_date is not None:
        t_start_exp = filter_spec.start_date
        t_end_exp = filter_spec.end_date
    elif filter_spec.start_date is not None:
        t_start_exp = filter_spec.start_date
        end_candidates = [today, t_start_exp]
        if grouped:
            end_candidates.append(max(grouped))
        t_end_exp = max(end_candidates)
    elif filter_spec.end_date is not None:
        if grouped:
            t_end_exp = filter_spec.end_date
            t_start_exp = min(min(grouped), t_end_exp)
    elif grouped:
        t_start_exp = min(grouped)
        t_end_exp = max(grouped)

    if t_start_exp is None or t_end_exp is None or t_start_exp > t_end_exp:
        return []
    return [t_start_exp + timedelta(days=i) for i in range((t_end_exp - t_start_exp).days + 1)]


def build_worker_daily_report(
    transactions: Sequence[StoredTransaction],
    filter_spec: DateFilterSpec,
    *,
    reference_date: date | None = None,
) -> WorkerDailyReport:
    """Aggregate worker-base daily production excluding bonuses, withdrawals, and no-credit."""
    grouped: dict[date, list[tuple[Category, WorkerImpact, int | None]]] = {}
    cut_all_dates: list[date] = []

    for tx in transactions:
        if not _matches_filter(tx, filter_spec):
            continue
        if filter_spec.mode == DateFilterMode.PENDING_CUT:
            cut_all_dates.append(tx.fecha)
        cat, impact = classify_transaction(tx.estado, tx.tipo)
        # Strict worker-base filter before grouping: prevents ghost zero-point dates
        # in sparse mode and avoids counting excluded-only rows as worker activity.
        if impact == WorkerImpact.NO:
            continue
        grouped.setdefault(tx.fecha, []).append((cat, impact, tx.puntos))

    today = reference_date if reference_date is not None else date.today()
    target_dates = _resolve_continuous_dates(filter_spec, grouped, cut_all_dates, today)

    rows: list[WorkerDailyRow] = []
    tot_cant_enc = 0
    tot_pts_enc = 0
    tot_cant_nc = 0
    tot_pts_nc = 0
    tot_cant_ppq = 0
    tot_pts_ppq = 0
    tot_cant_rev = 0
    tot_pts_rev = 0
    tot_base_pts = 0

    for dt in target_dates:
        day_items = grouped.get(dt)
        if not day_items:
            rows.append(
                WorkerDailyRow(
                    fecha=dt,
                    cant_encuestas=0,
                    pts_encuestas=0,
                    cant_no_calif=0,
                    pts_no_calif=0,
                    cant_perfil_poll_quick=0,
                    pts_perfil_poll_quick=0,
                    cant_reversiones=0,
                    reversiones_pts=0,
                    total_base_pts=0,
                    equivalente_usd=Decimal("0.00"),
                    tasa_descalificacion_pct=Decimal("0.00"),
                    has_activity=False,
                )
            )
            continue

        cant_enc = 0
        pts_enc = 0
        cant_nc = 0
        pts_nc = 0
        cant_ppq = 0
        pts_ppq = 0
        cant_rev = 0
        pts_rev = 0

        for cat, impact, raw_pts in day_items:
            pts = raw_pts or 0
            if impact == WorkerImpact.REVERSAL:
                cant_rev += 1
                pts_rev += compute_worker_points(impact, raw_pts)
            elif cat == Category.SURVEY:
                cant_enc += 1
                pts_enc += pts
            elif cat == Category.DISQUALIFIED:
                cant_nc += 1
                pts_nc += pts
            else:
                # Category.PROFILE_POLL_QUICK (or approved Category.OTHER worker items)
                cant_ppq += 1
                pts_ppq += pts

        day_base = pts_enc + pts_nc + pts_ppq + pts_rev
        day_usd = (Decimal(day_base) / POINTS_PER_USD).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
        day_disq_pct = _calc_disqualification_pct(cant_enc, cant_nc)

        rows.append(
            WorkerDailyRow(
                fecha=dt,
                cant_encuestas=cant_enc,
                pts_encuestas=pts_enc,
                cant_no_calif=cant_nc,
                pts_no_calif=pts_nc,
                cant_perfil_poll_quick=cant_ppq,
                pts_perfil_poll_quick=pts_ppq,
                cant_reversiones=cant_rev,
                reversiones_pts=pts_rev,
                total_base_pts=day_base,
                equivalente_usd=day_usd,
                tasa_descalificacion_pct=day_disq_pct,
                has_activity=True,
            )
        )

        tot_cant_enc += cant_enc
        tot_pts_enc += pts_enc
        tot_cant_nc += cant_nc
        tot_pts_nc += pts_nc
        tot_cant_ppq += cant_ppq
        tot_pts_ppq += pts_ppq
        tot_cant_rev += cant_rev
        tot_pts_rev += pts_rev
        tot_base_pts += day_base

    tot_usd = (Decimal(tot_base_pts) / POINTS_PER_USD).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
    tot_disq_pct = _calc_disqualification_pct(tot_cant_enc, tot_cant_nc)
    active_days = sum(1 for row in rows if row.has_activity)

    return WorkerDailyReport(
        filter_spec=filter_spec,
        rows=tuple(rows),
        total_cant_encuestas=tot_cant_enc,
        total_pts_encuestas=tot_pts_enc,
        total_cant_no_calif=tot_cant_nc,
        total_pts_no_calif=tot_pts_nc,
        total_cant_perfil_poll_quick=tot_cant_ppq,
        total_pts_perfil_poll_quick=tot_pts_ppq,
        total_cant_reversiones=tot_cant_rev,
        total_reversiones_pts=tot_pts_rev,
        total_base_pts=tot_base_pts,
        total_equivalente_usd=tot_usd,
        total_tasa_descalificacion_pct=tot_disq_pct,
        total_days=len(rows),
        active_days=active_days,
        is_continuous=filter_spec.include_empty_days,
    )
