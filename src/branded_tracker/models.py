"""Immutable domain models, enums, and strict Decimal helpers for branded-tracker."""

from __future__ import annotations

from dataclasses import dataclass, replace
from datetime import date
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from enum import StrEnum
from pathlib import Path

from branded_tracker.config import (
    DEFAULT_ALERT_THRESHOLD_USD as DEFAULT_ALERT_THRESHOLD_USD,
)
from branded_tracker.config import (
    DEFAULT_BACKUP_DIRNAME as DEFAULT_BACKUP_DIRNAME,
)
from branded_tracker.config import (
    DEFAULT_EDITOR as DEFAULT_EDITOR,
)
from branded_tracker.config import (
    DEFAULT_EXCEL_FILENAME as DEFAULT_EXCEL_FILENAME,
)
from branded_tracker.config import (
    DEFAULT_NEW_CUT_RATE as DEFAULT_NEW_CUT_RATE,
)
from branded_tracker.config import (
    DEFAULT_REPORTS_DIRNAME as DEFAULT_REPORTS_DIRNAME,
)
from branded_tracker.config import (
    AppConfig as AppConfig,
)
from branded_tracker.config import (
    ConfigSource as ConfigSource,
)
from branded_tracker.config import (
    load_app_config as load_app_config,
)

POINTS_PER_USD = Decimal("100")
TWO_PLACES = Decimal("0.01")
THREE_PLACES = Decimal("0.001")
FOUR_PLACES = Decimal("0.0001")

LEGACY_CUT_RATE = Decimal("0.50")


class TransactionStatus(StrEnum):
    """Canonical transaction status values stored or processed by branded-tracker."""

    APPROVED = "Approved"
    REJECTED_PENDING = "Rejected"
    REJECTED_REVERSAL = "Rejected (Reversión)"
    REJECTED_NO_CREDIT = "Rejected (Sin crédito)"


class Category(StrEnum):
    """Accounting categories matching the Transacciones!G formula."""

    SURVEY = "Encuesta"
    DISQUALIFIED = "No calificada"
    PROFILE_POLL_QUICK = "Perfil / Poll / Quick"
    BONUS_RANKING = "Bono Semanal/Ranking"
    WITHDRAWAL = "Retiro"
    REVERSAL = "Reversión (Rechazada)"
    REJECTED_NO_CREDIT = "Rechazada (Sin crédito)"
    OTHER = "Otro"


class WorkerImpact(StrEnum):
    """Worker accounting impact matching the Transacciones!H formula."""

    YES = "Sí"
    NO = "No"
    REVERSAL = "Reversión"


CanonicalKey = tuple[
    date,
    str,
    str,
    str,
    int | None,
    Decimal | None,
]


def parse_decimal_strict(value: str | int | Decimal) -> Decimal:
    """Convert str, int, or Decimal to Decimal strictly rejecting native float."""
    if isinstance(value, float):
        msg = "Se prohíbe el uso de float para montos monetarios o tasas; use str, int o Decimal."
        raise TypeError(msg)
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    cleaned = value.strip().replace(",", "").replace("$", "").strip()
    if not cleaned:
        msg = "Valor numérico vacío."
        raise ValueError(msg)
    try:
        return Decimal(cleaned)
    except InvalidOperation as exc:
        msg = f"Valor Decimal inválido: {value!r}"
        raise ValueError(msg) from exc


def quantize_usd(amount: Decimal | None) -> Decimal | None:
    """Normalize a USD amount to 2 decimal places using ROUND_HALF_UP."""
    if amount is None:
        return None
    return amount.quantize(TWO_PLACES, rounding=ROUND_HALF_UP)


def normalize_base_status(estado: TransactionStatus) -> str:
    """Collapse Rejected variants to 'Rejected' for canonical deduplication."""
    if estado in (
        TransactionStatus.REJECTED_PENDING,
        TransactionStatus.REJECTED_REVERSAL,
        TransactionStatus.REJECTED_NO_CREDIT,
    ):
        return "Rejected"
    return "Approved"


def normalize_details_text(detalles: str) -> str:
    """Collapse repeated whitespace in transaction details."""
    return " ".join(detalles.split())


@dataclass(frozen=True, slots=True)
class ParsedRecord:
    """Single cleaned transaction parsed from raw Branded Surveys text."""

    fecha: date
    estado: TransactionStatus
    tipo: str
    detalles: str
    puntos: int | None
    retiro_usd: Decimal | None
    taken_on_date: date | None = None
    block_index: int = 0
    raw_line_no: int = 0

    def canonical_key(self) -> CanonicalKey:
        """Return normalized deduplication fingerprint."""
        return (
            self.fecha,
            normalize_base_status(self.estado),
            self.tipo.strip(),
            normalize_details_text(self.detalles),
            self.puntos,
            quantize_usd(self.retiro_usd),
        )

    def with_status(self, new_status: TransactionStatus) -> ParsedRecord:
        """Return an immutable copy with an updated status."""
        return replace(self, estado=new_status)


@dataclass(frozen=True, slots=True)
class StoredTransaction:
    """Transaction persisted in the Transacciones worksheet."""

    row_number: int
    fecha: date
    estado: TransactionStatus
    tipo: str
    detalles: str
    puntos: int | None
    retiro_usd: Decimal | None
    corte: str
    pago_corte_usd: Decimal | None = None

    def canonical_key(self) -> CanonicalKey:
        """Return normalized deduplication fingerprint."""
        return (
            self.fecha,
            normalize_base_status(self.estado),
            self.tipo.strip(),
            normalize_details_text(self.detalles),
            self.puntos,
            quantize_usd(self.retiro_usd),
        )


@dataclass(frozen=True, slots=True)
class CutRateInfo:
    """Cut metadata and protected commission rate from Resumen de Cortes y Pagos."""

    corte: str
    numero: int
    pagado: bool
    tasa: Decimal
    fecha_inicio: date | None = None
    fecha_cierre: date | None = None


@dataclass(frozen=True, slots=True)
class DeduplicationResult:
    """Deterministic output of the 2-layer deduplication engine."""

    new_records: tuple[ParsedRecord, ...]
    layer1_omitted: tuple[ParsedRecord, ...]
    layer2_omitted: tuple[ParsedRecord, ...]
    ambiguous_records: tuple[ParsedRecord, ...]
    anchor_matched: tuple[StoredTransaction, ...]
    strategy_used: str
    ambiguous_reason: str | None = None


@dataclass(frozen=True, slots=True)
class RejectionResolution:
    """Deterministic automatic classification outcome for a Rejected survey."""

    record: ParsedRecord
    resolved_status: TransactionStatus
    taken_on_date: date | None
    matched_row: StoredTransaction | ParsedRecord | None
    match_source: str | None
    reason: str


@dataclass(frozen=True, slots=True)
class DateGapWarning:
    """Non-blocking calendar gap detected between Excel tail and a newly loaded batch."""

    last_excel_date: date
    first_new_date: date
    missing_start: date
    missing_end: date
    missing_days: int


@dataclass(frozen=True, slots=True)
class DailyBreakdown:
    """Aggregated accounting row for a unique (fecha, corte) pair."""

    fecha: date
    corte: str
    cant_encuestas: int
    pts_encuestas: int
    cant_no_calif: int
    pts_no_calif: int
    pts_perfil_poll_quick: int
    reversiones_pts: int
    total_base_trabajador_pts: int
    comision_dia_usd: Decimal
    bonos_pts: int
    rechazadas_sin_credito_pts: int
    total_aprobado_pts: int
    retiros_dia_usd: Decimal


@dataclass(frozen=True, slots=True)
class CutSummary:
    """Aggregated accounting metrics for a single payment cut."""

    corte: str
    tasa: Decimal
    registros: int
    pts_aprobados_brutos: int
    reversiones_pts: int
    produccion_neta_pts: int
    produccion_neta_usd: Decimal
    bonos_pts: int
    rechazadas_sin_credito_pts: int
    base_neta_trabajador_pts: int
    comision_calculada_usd: Decimal
    pago_real_usd: Decimal
    bono_motivacional_usd: Decimal
    saldo_pendiente_usd: Decimal
    retiros_usd: Decimal
    ganancia_neta_propia_usd: Decimal
    fecha_inicio: date | None = None
    fecha_cierre: date | None = None


@dataclass(frozen=True, slots=True)
class BalanceConciliation:
    """Platform balance reconciliation summary across all cuts."""

    produccion_neta_acumulada_pts: int
    retiros_realizados_pts: int
    saldo_teorico_pts: int
    saldo_teorico_usd: Decimal
    bonos_motivacionales_usd: Decimal


@dataclass(frozen=True, slots=True)
class AlertEvaluation:
    """Evaluation of the pending cut against the $100.00 USD alert threshold."""

    corte: str
    tasa: Decimal
    threshold_usd: Decimal
    threshold_pts: int
    base_trabajador_pts: int
    base_trabajador_usd: Decimal
    comision_acumulada_usd: Decimal
    produccion_total_pts: int
    produccion_total_usd: Decimal
    progress_ratio: Decimal
    worker_goal_reached: bool
    total_only_reached: bool
    fecha_inicio: date | None = None
    fecha_cierre: date | None = None


@dataclass(frozen=True, slots=True)
class AuditReport:
    """Read-only structural and accounting audit report of the workbook."""

    schema_migrated: bool
    formula_errors: tuple[str, ...]
    unclassified_rows: tuple[int, ...]
    structural_warnings: tuple[str, ...]
    total_surveys: int
    total_disqualified: int
    disqualification_rate_pct: Decimal
    theoretical_balance_pts: int
    platform_balance_pts: int | None
    balance_diff_pts: int | None


class DateFilterMode(StrEnum):
    """Supported date-filtering modes for the operational daily worker report."""

    PENDING_CUT = "pending_cut"
    ALL = "all"
    DAY = "day"
    WEEK = "week"
    MONTH = "month"
    RANGE = "range"


@dataclass(frozen=True, slots=True)
class DateFilterSpec:
    """Resolved date/cut filter specification for 'branded diario'."""

    mode: DateFilterMode
    label: str
    slug: str
    start_date: date | None = None
    end_date: date | None = None
    corte_name: str | None = None
    include_empty_days: bool = False


@dataclass(frozen=True, slots=True)
class WorkerDailyRow:
    """Single calendar-day row of worker-base production (excludes bonuses/withdrawals)."""

    fecha: date
    cant_encuestas: int
    pts_encuestas: int
    cant_no_calif: int
    pts_no_calif: int
    cant_perfil_poll_quick: int
    pts_perfil_poll_quick: int
    cant_reversiones: int
    reversiones_pts: int
    total_base_pts: int
    equivalente_usd: Decimal
    tasa_descalificacion_pct: Decimal
    has_activity: bool = True


@dataclass(frozen=True, slots=True)
class WorkerDailyReport:
    """Aggregated operational daily report for the worker over a resolved filter."""

    filter_spec: DateFilterSpec
    rows: tuple[WorkerDailyRow, ...]
    total_cant_encuestas: int
    total_pts_encuestas: int
    total_cant_no_calif: int
    total_pts_no_calif: int
    total_cant_perfil_poll_quick: int
    total_pts_perfil_poll_quick: int
    total_cant_reversiones: int
    total_reversiones_pts: int
    total_base_pts: int
    total_equivalente_usd: Decimal
    total_tasa_descalificacion_pct: Decimal
    total_days: int = 0
    active_days: int = 0
    is_continuous: bool = False


@dataclass(frozen=True, slots=True)
class WeekOption:
    """Selectable ISO-8601 week summary for interactive 'branded diario --elegir-semana'."""

    index: int
    iso_year: int
    iso_week: int
    week_code: str
    monday: date
    sunday: date
    relative_offset: int
    relative_label: str
    range_label: str
    active_days: int
    base_trabajador_pts: int
    equivalente_usd: Decimal


@dataclass(frozen=True, slots=True)
class SyncCopyResult:
    """Result of copying the saved workbook to an external synchronized path."""

    synced: bool
    destination: Path | None
    warning: str | None = None
