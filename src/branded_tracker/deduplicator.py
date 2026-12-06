"""Deterministic 2-layer deduplication engine with homogeneous-anchor protection."""

from __future__ import annotations

from collections import Counter
from collections.abc import Sequence

from branded_tracker.models import (
    CanonicalKey,
    DeduplicationResult,
    ParsedRecord,
    StoredTransaction,
)


def _contains_contiguous_subslice(
    haystack: Sequence[CanonicalKey],
    needle: Sequence[CanonicalKey],
) -> bool:
    """Return True if needle occurs contiguously inside haystack."""
    n_len = len(needle)
    if n_len == 0 or n_len > len(haystack):
        return False
    limit = len(haystack) - n_len + 1
    needle_list = list(needle)
    haystack_list = list(haystack)
    return any(haystack_list[idx : idx + n_len] == needle_list for idx in range(limit))


def deduplicate_layer1_intrapaste(
    records: Sequence[ParsedRecord],
) -> tuple[list[ParsedRecord], list[ParsedRecord], list[ParsedRecord]]:
    """Layer 1: Trim duplicate pages or diverse boundary overlaps across header-split blocks.

    Returns (kept_records, layer1_omitted, layer1_ambiguous).
    Never drops identical items within a single block or homogeneous page-break boundaries.
    """
    if not records:
        return [], [], []

    blocks: list[list[ParsedRecord]] = []
    for rec in records:
        if not blocks or blocks[-1][0].block_index != rec.block_index:
            blocks.append([rec])
        else:
            blocks[-1].append(rec)

    if len(blocks) <= 1:
        return list(records), [], []

    acc: list[ParsedRecord] = list(blocks[0])
    omitted: list[ParsedRecord] = []
    ambiguous: list[ParsedRecord] = []

    for blk in blocks[1:]:
        acc_keys = [r.canonical_key() for r in acc]
        blk_keys = [r.canonical_key() for r in blk]

        # 1. Whole-block duplicate page check
        if len(blk) >= 2 and _contains_contiguous_subslice(acc_keys, blk_keys):
            if len(set(blk_keys)) >= 2:
                omitted.extend(blk)
            else:
                ambiguous.extend(blk)
            continue

        # 2. Exact boundary overlap acc[-k:] == blk[:k]
        max_k = min(len(acc), len(blk))
        matched_k = 0
        for k in range(max_k, 0, -1):
            if acc_keys[-k:] == blk_keys[:k]:
                matched_k = k
                break

        if matched_k == 0:
            acc.extend(blk)
            continue

        overlap_keys = blk_keys[:matched_k]
        if matched_k >= 2 and len(set(overlap_keys)) >= 2:
            omitted.extend(blk[:matched_k])
            acc.extend(blk[matched_k:])
        else:
            # Golden Rule protection: k == 1 or homogeneous run (e.g. Gift 2pts across page break)
            ambiguous.extend(blk[:matched_k])
            acc.extend(blk[matched_k:])

    return acc, omitted, ambiguous


def _find_best_anchor(
    excel_window: Sequence[StoredTransaction],
    batch_le: Sequence[ParsedRecord],
) -> tuple[int, int, int] | None:
    """Find best contiguous match (i, j, L) with L >= 2 reaching Excel tail or full batch."""
    e_keys = [tx.canonical_key() for tx in excel_window]
    b_keys = [rec.canonical_key() for rec in batch_le]
    e_len = len(e_keys)
    b_len = len(b_keys)

    best: tuple[int, int, int] | None = None
    best_rank: tuple[int, int, int, int, int] | None = None

    for i in range(e_len):
        for j in range(b_len):
            if e_keys[i] != b_keys[j]:
                continue
            length = 1
            while (
                i + length < e_len
                and j + length < b_len
                and e_keys[i + length] == b_keys[j + length]
            ):
                length += 1
            if length < 2:
                continue

            reaches_excel_tail = int(i + length == e_len)
            covers_full_batch = int(j + length == b_len)
            if not (reaches_excel_tail or covers_full_batch):
                continue

            diversity = int(len(set(b_keys[j : j + length])) >= 2)
            rank = (reaches_excel_tail, diversity, length, i + length, j + length)
            if best_rank is None or rank > best_rank:
                best_rank = rank
                best = (i, j, length)

    return best


def normalize_chronological_order(
    records: Sequence[ParsedRecord],
    existing: Sequence[StoredTransaction],
) -> list[ParsedRecord]:
    """Normalize pasted records to chronological order (oldest -> newest)."""
    if len(records) <= 1:
        return list(records)

    first_date = records[0].fecha
    last_date = records[-1].fecha

    if first_date > last_date:
        # Standard Branded Surveys web table order (newest at top -> oldest at bottom).
        reversed_list = list(reversed(records))
        return sorted(reversed_list, key=lambda r: r.fecha)

    if first_date < last_date:
        return sorted(records, key=lambda r: r.fecha)

    # Single-day batch (first_date == last_date): orient to maximize diverse tail anchor if present,
    # defaulting to reversed(records) since Branded Surveys lists newest items first.
    backward = list(reversed(records))
    forward = list(records)
    same_day_excel = [tx for tx in existing if tx.fecha == first_date]
    if not same_day_excel:
        return backward

    anchor_back = _find_best_anchor(same_day_excel, backward)
    anchor_fwd = _find_best_anchor(same_day_excel, forward)

    def _diverse_len(anchor: tuple[int, int, int] | None, seq: Sequence[ParsedRecord]) -> int:
        if anchor is None:
            return 0
        _, j, length = anchor
        keys = [r.canonical_key() for r in seq[j : j + length]]
        return length if len(set(keys)) >= 2 else 0

    if _diverse_len(anchor_fwd, forward) > _diverse_len(anchor_back, backward):
        return forward
    return backward


def deduplicate_batch(
    records: Sequence[ParsedRecord],
    existing: Sequence[StoredTransaction],
) -> DeduplicationResult:
    """Run deterministic Layer 1 (intra-paste) and Layer 2 (against Excel) deduplication."""
    layer1_kept, layer1_omitted, layer1_ambiguous = deduplicate_layer1_intrapaste(records)
    ordered = normalize_chronological_order(layer1_kept, existing)
    ordered_l1_ambiguous = normalize_chronological_order(layer1_ambiguous, existing)

    if not existing:
        reason = (
            "Borde homogéneo o de 1 fila entre bloques del mismo pegado."
            if ordered_l1_ambiguous
            else None
        )
        return DeduplicationResult(
            new_records=tuple(ordered),
            layer1_omitted=tuple(layer1_omitted),
            layer2_omitted=(),
            ambiguous_records=tuple(ordered_l1_ambiguous),
            anchor_matched=(),
            strategy_used="empty_excel",
            ambiguous_reason=reason,
        )

    max_excel_date = existing[-1].fecha
    batch_le = [r for r in ordered if r.fecha <= max_excel_date]
    batch_gt = [r for r in ordered if r.fecha > max_excel_date]

    if not batch_le:
        reason = (
            "Borde homogéneo o de 1 fila entre bloques del mismo pegado."
            if ordered_l1_ambiguous
            else None
        )
        return DeduplicationResult(
            new_records=tuple(batch_gt),
            layer1_omitted=tuple(layer1_omitted),
            layer2_omitted=(),
            ambiguous_records=tuple(ordered_l1_ambiguous),
            anchor_matched=(),
            strategy_used="strictly_new",
            ambiguous_reason=reason,
        )

    min_batch_date = batch_le[0].fecha
    excel_window = [tx for tx in existing if tx.fecha >= min_batch_date]
    best_anchor = _find_best_anchor(excel_window, batch_le)

    if best_anchor is not None:
        i, j, length = best_anchor
        anchor_slice = batch_le[j : j + length]
        anchor_keys = [r.canonical_key() for r in anchor_slice]
        matched_excel = tuple(excel_window[i : i + length])

        if len(set(anchor_keys)) >= 2:
            if i + length == len(excel_window):
                omitted_l2 = batch_le[: j + length]
                new_from_le = batch_le[j + length :]
            else:
                # Covers full batch_le (j + length == len(batch_le)) as exact historical slice
                omitted_l2 = batch_le
                new_from_le = []

            reason = (
                "Borde homogéneo o de 1 fila entre bloques del mismo pegado."
                if ordered_l1_ambiguous
                else None
            )
            return DeduplicationResult(
                new_records=tuple(new_from_le + batch_gt),
                layer1_omitted=tuple(layer1_omitted),
                layer2_omitted=tuple(omitted_l2),
                ambiguous_records=tuple(ordered_l1_ambiguous),
                anchor_matched=matched_excel,
                strategy_used="tail_anchor",
                ambiguous_reason=reason,
            )

        # Homogeneous anchor (len(set(anchor_keys)) == 1): NEVER omit silently!
        homog_reason = (
            "Ancla homogénea en la cola del Excel (registros idénticos consecutivos sin "
            "transacción distintiva de referencia, ej. múltiples 'Gift 2 Points'). "
            "Confirme manualmente si corresponden a registros nuevos o solapados."
        )
        return DeduplicationResult(
            new_records=tuple(batch_gt),
            layer1_omitted=tuple(layer1_omitted),
            layer2_omitted=(),
            ambiguous_records=tuple(ordered_l1_ambiguous + batch_le),
            anchor_matched=matched_excel,
            strategy_used="homogeneous_anchor",
            ambiguous_reason=homog_reason,
        )

    # Layer 2.3 Fallback: Multiset difference by date when no L >= 2 tail/batch anchor exists.
    excel_by_date: dict[object, Counter[CanonicalKey]] = {}
    for tx in excel_window:
        excel_by_date.setdefault(tx.fecha, Counter())[tx.canonical_key()] += 1

    omitted_multiset: list[ParsedRecord] = []
    ambiguous_multiset: list[ParsedRecord] = list(ordered_l1_ambiguous)

    # Special safety guard: if batch_le is a single record matching the tail of Excel, do not
    # drop it silently via multiset without HITL confirmation (weak 1-row anchor).
    if (
        len(batch_le) == 1
        and excel_window
        and batch_le[0].canonical_key() == excel_window[-1].canonical_key()
    ):
        ambiguous_multiset.append(batch_le[0])
        return DeduplicationResult(
            new_records=tuple(batch_gt),
            layer1_omitted=tuple(layer1_omitted),
            layer2_omitted=(),
            ambiguous_records=tuple(ambiguous_multiset),
            anchor_matched=(excel_window[-1],),
            strategy_used="multiset_fallback",
            ambiguous_reason=(
                "Ancla débil de 1 sola fila idéntica al final del Excel; "
                "requiere confirmación manual para descartar pérdida de registro legítimo."
            ),
        )

    remaining_counts = {dt: Counter(cnt) for dt, cnt in excel_by_date.items()}
    for rec in batch_le:
        key = rec.canonical_key()
        day_counter = remaining_counts.get(rec.fecha)
        if day_counter is not None and day_counter[key] > 0:
            day_counter[key] -= 1
            omitted_multiset.append(rec)
        else:
            ambiguous_multiset.append(rec)

    fallback_reason = (
        "Sin ancla contigua diversa (L >= 2); se aplicó diferencia de multiconjunto por fecha "
        "marcando excedentes para revisión manual."
        if ambiguous_multiset
        else None
    )
    return DeduplicationResult(
        new_records=tuple(batch_gt),
        layer1_omitted=tuple(layer1_omitted),
        layer2_omitted=tuple(omitted_multiset),
        ambiguous_records=tuple(ambiguous_multiset),
        anchor_matched=(),
        strategy_used="multiset_fallback",
        ambiguous_reason=fallback_reason,
    )
