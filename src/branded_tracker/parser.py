"""Tolerant raw Branded Surveys parser, multiline merger, and year inference."""

from __future__ import annotations

import re
from datetime import date
from decimal import Decimal

from branded_tracker.models import (
    POINTS_PER_USD,
    ParsedRecord,
    TransactionStatus,
    normalize_details_text,
    parse_decimal_strict,
    quantize_usd,
)


class ParseError(ValueError):
    """Raised when a raw line cannot be parsed into a valid Branded Surveys record."""

    def __init__(self, message: str, line_no: int | None = None, raw_line: str = "") -> None:
        prefix = f"Línea {line_no}: " if line_no is not None else ""
        detail = f" ({raw_line!r})" if raw_line else ""
        super().__init__(f"{prefix}{message}{detail}")
        self.line_no = line_no
        self.raw_line = raw_line


_MONTH_MAP: dict[str, int] = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}

_MONTH_ABBR: dict[int, str] = {
    1: "Jan",
    2: "Feb",
    3: "Mar",
    4: "Apr",
    5: "May",
    6: "Jun",
    7: "Jul",
    8: "Aug",
    9: "Sep",
    10: "Oct",
    11: "Nov",
    12: "Dec",
}

# Ordered longest-first so multi-word types match before prefixes like "Survey".
_CANONICAL_TYPES: tuple[str, ...] = (
    "Elite Badge Bonus",
    "Elite Survey Bonus",
    "Profile Survey",
    "Quick Question",
    "Survey OQ",
    "Leaderboard",
    "Withdrawal",
    "Survey",
    "Gift",
    "Poll",
)

_CANONICAL_TYPE_BY_LOWER: dict[str, str] = {t.lower(): t for t in _CANONICAL_TYPES}

_ARTIFACT_RE = re.compile(r"\binfo[-_](?:blue|outline)\b", re.IGNORECASE)

_HEADER_RE = re.compile(
    r"^(?:(?:date|status)[\s\t]+)*type[\s\t]+details[\s\t]+(?:amount|points)[\s\t]+date"
    r"(?:[\s\t]+status)?$",
    re.IGNORECASE,
)

_TAKEN_ON_CONTINUATION_RE = re.compile(
    r"^Taken\s+On\s+([A-Za-z]{3,9}\.?\s+\d{1,2}(?:st|nd|rd|th)?(?:,?\s+\d{4})?)(.*)$",
    re.IGNORECASE,
)

_DETAILS_TAKEN_ON_RE = re.compile(
    r"(?:\s*-\s*|\s+)Taken\s+On\s+([A-Za-z]{3,9}\.?\s+\d{1,2}(?:st|nd|rd|th)?(?:,?\s+\d{4})?)\s*$",
    re.IGNORECASE,
)

_TRAILING_DATE_RE = re.compile(
    r"[\s\t]+("
    r"(?:[A-Za-z]{3,9}\.?\s+\d{1,2}(?:st|nd|rd|th)?(?:,?\s+\d{4})?)"
    r"|(?:\d{4}-\d{2}-\d{2})"
    r"|(?:\d{1,2}/\d{1,2}/\d{2,4})"
    r")$"
)

_TRAILING_AMOUNT_RE = re.compile(
    r"[\s\t]+("
    r"(?:[+-]?\$\s*|\$\s*[+-]?)\d[\d,]*(?:\.\d{1,2})?"
    r"|[+-]?\d[\d,]*(?:\.\d{1,2})?\s*USD"
    r"|[+-]?\d[\d,]*\s*(?:Points?|Pts?\.?)"
    r"|[+-]?\d[\d,]*(?:\.\d{1,2})?"
    r")$",
    re.IGNORECASE,
)

_TRAILING_STATUS_RE = re.compile(
    r"^(.+?)[\s\t]+(Approved|Rejected(?:\s*\((?:Reversi[oó]n|Sin\s+cr[eé]dito)\))?|Pending)$",
    re.IGNORECASE,
)

_LEADING_STATUS_RE = re.compile(
    r"^(Approved|Rejected(?:\s*\((?:Reversi[oó]n|Sin\s+cr[eé]dito)\))?|Pending)[\s\t]+(.+)$",
    re.IGNORECASE,
)

_MONTH_DAY_TOKEN_RE = re.compile(
    r"^([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?(?:,?\s+(\d{4}))?$"
)


def _parse_month_day_components(token: str) -> tuple[int, int, int | None]:
    """Extract (month, day, explicit_year) from a Month-Day string without locale reliance."""
    cleaned = " ".join(token.strip().split())
    match = _MONTH_DAY_TOKEN_RE.match(cleaned)
    if match is None:
        raise ValueError(f"Formato Mes/Día no reconocido: {token!r}")
    month_key = match.group(1).lower()
    month = _MONTH_MAP.get(month_key)
    if month is None:
        raise ValueError(f"Mes no reconocido: {match.group(1)!r}")
    day = int(match.group(2))
    explicit_year = int(match.group(3)) if match.group(3) is not None else None
    # Validate calendar day against a reference leap year first (rejects e.g. Feb 30 / Nov 31).
    try:
        date(2024, month, day)
    except ValueError as exc:
        raise ValueError(f"Día inválido para el mes en {token!r}") from exc
    return month, day, explicit_year


def infer_transaction_date(date_token: str, anchor_date: date) -> date:
    """Infer full transaction date anchored to anchor_date with Dec<->Jan & Feb 29 safety."""
    cleaned = " ".join(date_token.strip().split())

    # 1. Explicit ISO YYYY-MM-DD
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", cleaned):
        parts = cleaned.split("-")
        return date(int(parts[0]), int(parts[1]), int(parts[2]))

    # 2. Explicit slash MM/DD/YYYY or MM/DD/YY
    slash_match = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", cleaned)
    if slash_match is not None:
        month = int(slash_match.group(1))
        day = int(slash_match.group(2))
        year = int(slash_match.group(3))
        if year < 100:
            year += 2000
        return date(year, month, day)

    # 3. Month Day[, Year]
    month, day, explicit_year = _parse_month_day_components(cleaned)
    if explicit_year is not None:
        return date(explicit_year, month, day)

    candidates: list[date] = []
    for year in (anchor_date.year - 1, anchor_date.year, anchor_date.year + 1):
        try:
            candidates.append(date(year, month, day))
        except ValueError:
            continue

    # Fallback if Feb 29 was pasted while anchor_date is >1 year away from a leap year.
    if not candidates:
        for year in range(anchor_date.year - 4, anchor_date.year + 5):
            try:
                candidates.append(date(year, month, day))
            except ValueError:
                continue

    if not candidates:
        raise ValueError(f"No se pudo resolver una fecha válida para {date_token!r}")

    return min(candidates, key=lambda cand: abs((cand - anchor_date).days))


def infer_taken_on_date(taken_on_token: str, tx_date: date) -> date:
    """Infer the Taken On date (always <= tx_date) safely skipping non-leap years."""
    month, day, explicit_year = _parse_month_day_components(taken_on_token)
    if explicit_year is not None:
        return date(explicit_year, month, day)

    # Search backwards from tx_date.year; try..except skips non-leap years for Feb 29.
    for offset in range(0, 8):
        candidate_year = tx_date.year - offset
        try:
            candidate = date(candidate_year, month, day)
        except ValueError:
            continue
        if candidate <= tx_date:
            return candidate

    raise ValueError(f"No se pudo inferir Taken On para {taken_on_token!r} respecto a {tx_date}")


def _clean_raw_line(raw: str) -> str:
    """Strip BOM, NBSP, surrounding spaces, and DOM icon artifacts while preserving tabs."""
    text = raw.replace("\ufeff", "").replace("\u00a0", " ")
    text = _ARTIFACT_RE.sub("", text)
    # Clean trailing spaces/tabs per tab segment without collapsing actual tab separators.
    if "\t" in text:
        segments = [" ".join(seg.split()) for seg in text.split("\t")]
        while segments and not segments[0]:
            segments.pop(0)
        while segments and not segments[-1]:
            segments.pop()
        return "\t".join(segments)
    return text.strip()


def _prenormalize_lines(raw_text: str) -> list[tuple[str, int, str]]:
    """Phase 1 & 2: Clean artifacts, merge multiline 'Taken On' lines, and mark headers.

    Returns tuples of (kind, line_no, text) where kind is 'HEADER' or 'DATA'.
    """
    normalized: list[tuple[str, int, str]] = []

    for line_no, raw_line in enumerate(raw_text.splitlines(), start=1):
        cleaned = _clean_raw_line(raw_line)
        if not cleaned:
            continue

        if _HEADER_RE.match(cleaned) is not None:
            normalized.append(("HEADER", line_no, ""))
            continue

        cont_match = _TAKEN_ON_CONTINUATION_RE.match(cleaned)
        if cont_match is not None:
            if not normalized or normalized[-1][0] != "DATA":
                msg = "Línea de continuación 'Taken On' sin transacción previa."
                raise ParseError(msg, line_no=line_no, raw_line=raw_line)
            prev_kind, prev_line_no, prev_text = normalized[-1]
            taken_date_part = " ".join(cont_match.group(1).split())
            rest_part = cont_match.group(2)

            if rest_part.strip():
                # Standard Branded Surveys split: Line 1 ended mid-Details; Line 2 has
                # "Taken On <Mes Dia>\t<Amount>\t<Date>". Stitching with " - " restores full row.
                merged = f"{prev_text} - Taken On {taken_date_part}{rest_part}"
            else:
                # Variant where Line 1 already had Amount + Date and Line 2 only had "Taken On ...".
                date_m = _TRAILING_DATE_RE.search(prev_text)
                if date_m is not None:
                    before_date = prev_text[: date_m.start()]
                    amt_m = _TRAILING_AMOUNT_RE.search(before_date)
                    if amt_m is not None:
                        details_prefix = before_date[: amt_m.start()]
                        tail_cols = prev_text[amt_m.start() :]
                        merged = f"{details_prefix} - Taken On {taken_date_part}{tail_cols}"
                    else:
                        merged = f"{prev_text} - Taken On {taken_date_part}"
                else:
                    merged = f"{prev_text} - Taken On {taken_date_part}"

            normalized[-1] = (prev_kind, prev_line_no, merged)
            continue

        normalized.append(("DATA", line_no, cleaned))

    return normalized


def _parse_status_token(raw_status: str, line_no: int, raw_line: str) -> TransactionStatus:
    lowered = " ".join(raw_status.lower().split())
    if lowered == "pending":
        msg = "Transacción en estado 'Pending' aún no liquidada por la plataforma."
        raise ParseError(msg, line_no=line_no, raw_line=raw_line)
    if lowered == "approved":
        return TransactionStatus.APPROVED
    if "reversi" in lowered:
        return TransactionStatus.REJECTED_REVERSAL
    if "sin cr" in lowered:
        return TransactionStatus.REJECTED_NO_CREDIT
    if lowered.startswith("rejected"):
        return TransactionStatus.REJECTED_PENDING
    msg = f"Estado desconocido: {raw_status!r}"
    raise ParseError(msg, line_no=line_no, raw_line=raw_line)


def _split_type_and_details(left_segment: str, line_no: int, raw_line: str) -> tuple[str, str]:
    """Split Type and Details supporting both tabs and single/multiple spaces."""
    if "\t" in left_segment:
        parts = [p.strip() for p in left_segment.split("\t") if p.strip()]
        if len(parts) < 2:
            msg = "No se pudo separar Tipo y Detalles."
            raise ParseError(msg, line_no=line_no, raw_line=raw_line)
        raw_type = parts[0]
        raw_details = " - ".join(parts[1:]) if len(parts) > 2 else parts[1]
        canonical_type = _CANONICAL_TYPE_BY_LOWER.get(raw_type.lower(), raw_type)
        return canonical_type, normalize_details_text(raw_details)

    collapsed = left_segment.strip()
    lowered = collapsed.lower()
    for known_type in _CANONICAL_TYPES:
        prefix = known_type.lower()
        if lowered.startswith(prefix) and (
            len(collapsed) == len(prefix) or collapsed[len(prefix)].isspace()
        ):
            details = normalize_details_text(collapsed[len(prefix) :])
            if not details:
                details = known_type
            return known_type, details

    # Fallback for unknown types separated by 2+ spaces
    multi_space_parts = re.split(r"\s{2,}", collapsed, maxsplit=1)
    if len(multi_space_parts) == 2 and multi_space_parts[0] and multi_space_parts[1]:
        raw_type = multi_space_parts[0].strip()
        canonical_type = _CANONICAL_TYPE_BY_LOWER.get(raw_type.lower(), raw_type)
        return canonical_type, normalize_details_text(multi_space_parts[1])

    msg = "No se reconoció el Tipo de transacción ni separador válido hacia Detalles."
    raise ParseError(msg, line_no=line_no, raw_line=raw_line)


def _parse_amount(
    amount_token: str,
    tipo: str,
    current_status: TransactionStatus,
    line_no: int,
    raw_line: str,
) -> tuple[int | None, Decimal | None, TransactionStatus]:
    """Parse points or withdrawal USD strictly with int / Decimal."""
    token = amount_token.strip()
    lowered = token.lower()
    is_usd_explicit = "$" in token or lowered.endswith("usd")
    is_pts_explicit = "point" in lowered or "pt" in lowered

    if tipo == "Withdrawal" or is_usd_explicit:
        numeric_str = (
            re.sub(r"(?:points?|pts?\.?|usd|\$)", "", token, flags=re.IGNORECASE)
            .replace(",", "")
            .strip()
        )
        raw_dec = abs(parse_decimal_strict(numeric_str))
        if tipo == "Withdrawal" and is_pts_explicit and not is_usd_explicit:
            usd_val = quantize_usd(raw_dec / POINTS_PER_USD)
        else:
            usd_val = quantize_usd(raw_dec)
        if usd_val is None or usd_val <= Decimal("0"):
            msg = f"Monto de retiro inválido: {amount_token!r}"
            raise ParseError(msg, line_no=line_no, raw_line=raw_line)
        return None, usd_val, current_status

    numeric_pts_str = (
        re.sub(r"(?:points?|pts?\.?)", "", token, flags=re.IGNORECASE).replace(",", "").strip()
    )
    if not re.fullmatch(r"[+-]?\d+", numeric_pts_str):
        msg = f"Cantidad de puntos inválida: {amount_token!r}"
        raise ParseError(msg, line_no=line_no, raw_line=raw_line)

    signed_pts = int(numeric_pts_str)
    if signed_pts == 0:
        msg = "Los puntos de una transacción no pueden ser 0."
        raise ParseError(msg, line_no=line_no, raw_line=raw_line)

    effective_status = current_status
    if signed_pts < 0 and effective_status == TransactionStatus.APPROVED:
        effective_status = TransactionStatus.REJECTED_PENDING

    return abs(signed_pts), None, effective_status


def parse_raw_transactions(
    raw_text: str,
    anchor_date: date | None = None,
) -> list[ParsedRecord]:
    """Parse raw Branded Surveys pasted blocks into immutable ParsedRecord items."""
    effective_anchor = anchor_date if anchor_date is not None else date.today()
    current_anchor = effective_anchor

    prenormalized = _prenormalize_lines(raw_text)
    records: list[ParsedRecord] = []
    block_index = 0
    seen_data_in_current_block = False

    for kind, line_no, line_text in prenormalized:
        if kind == "HEADER":
            if seen_data_in_current_block:
                block_index += 1
                seen_data_in_current_block = False
            continue

        trailing_status: TransactionStatus | None = None
        working_line = line_text
        trailing_status_match = _TRAILING_STATUS_RE.match(working_line)
        if trailing_status_match is not None:
            trailing_status = _parse_status_token(
                trailing_status_match.group(2), line_no, line_text
            )
            working_line = trailing_status_match.group(1).strip()

        date_match = _TRAILING_DATE_RE.search(working_line)
        if date_match is None:
            raise ParseError(
                "No se encontró columna de Fecha al final de la fila.",
                line_no,
                line_text,
            )

        date_token = date_match.group(1)
        before_date = working_line[: date_match.start()]

        amount_match = _TRAILING_AMOUNT_RE.search(before_date)
        if amount_match is None:
            raise ParseError(
                "No se encontró columna de Monto/Puntos antes de la Fecha.",
                line_no,
                line_text,
            )

        amount_token = amount_match.group(1)
        left_part = before_date[: amount_match.start()].strip()
        if not left_part:
            raise ParseError("Faltan columnas de Tipo y Detalles.", line_no, line_text)

        status = trailing_status if trailing_status is not None else TransactionStatus.APPROVED
        status_match = _LEADING_STATUS_RE.match(left_part)
        if status_match is not None:
            status = _parse_status_token(status_match.group(1), line_no, line_text)
            left_part = status_match.group(2).strip()

        tipo, detalles = _split_type_and_details(left_part, line_no, line_text)

        try:
            tx_date = infer_transaction_date(date_token, current_anchor)
        except ValueError as exc:
            raise ParseError(str(exc), line_no=line_no, raw_line=line_text) from exc
        current_anchor = tx_date

        taken_on_date: date | None = None
        taken_match = _DETAILS_TAKEN_ON_RE.search(detalles)
        if taken_match is not None:
            raw_taken = taken_match.group(1)
            try:
                taken_on_date = infer_taken_on_date(raw_taken, tx_date)
            except ValueError as exc:
                raise ParseError(str(exc), line_no=line_no, raw_line=line_text) from exc
            base_details = normalize_details_text(detalles[: taken_match.start()])
            month_abbr = _MONTH_ABBR[taken_on_date.month]
            detalles = f"{base_details} - Taken On {month_abbr} {taken_on_date.day}"
            if status == TransactionStatus.APPROVED:
                status = TransactionStatus.REJECTED_PENDING

        puntos, retiro_usd, status = _parse_amount(amount_token, tipo, status, line_no, line_text)

        records.append(
            ParsedRecord(
                fecha=tx_date,
                estado=status,
                tipo=tipo,
                detalles=detalles,
                puntos=puntos,
                retiro_usd=retiro_usd,
                taken_on_date=taken_on_date,
                block_index=block_index,
                raw_line_no=line_no,
            )
        )
        seen_data_in_current_block = True

    return records
