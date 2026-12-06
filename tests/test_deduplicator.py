"""Unit tests for deduplicator.py (Layer 1, Layer 2, Gift bursts, homogeneous tail, multiset)."""

from __future__ import annotations

from datetime import date

from branded_tracker.deduplicator import deduplicate_batch
from branded_tracker.models import StoredTransaction, TransactionStatus
from branded_tracker.parser import parse_raw_transactions


def _make_stored(
    row_no: int,
    dt: date,
    tipo: str,
    detalles: str,
    puntos: int,
    estado: TransactionStatus = TransactionStatus.APPROVED,
) -> StoredTransaction:
    return StoredTransaction(
        row_number=row_no,
        fecha=dt,
        estado=estado,
        tipo=tipo,
        detalles=detalles,
        puntos=puntos,
        retiro_usd=None,
        corte="Corte 2 (Pendiente)",
        pago_corte_usd=None,
    )


def test_identical_gift_and_survey_bursts_never_dropped() -> None:
    """Golden Rule: 15 identical Gift 2pts + 2 Survey 175pts on same day stay 100% intact."""
    lines = ["Gift\tSurvey not a match\t2 Points\tDec 5" for _ in range(15)]
    lines.append("Survey\tSurvey Completion - Survey for you!\t175 Points\tDec 5")
    lines.append("Survey\tSurvey Completion - Survey for you!\t175 Points\tDec 5")
    parsed = parse_raw_transactions("\n".join(lines), anchor_date=date(2026, 12, 4))

    existing = [
        _make_stored(2, date(2026, 12, 4), "Survey", "Survey Completion - Survey for you!", 105)
    ]
    result = deduplicate_batch(parsed, existing)

    assert result.strategy_used == "strictly_new"
    assert len(result.new_records) == 17
    assert len(result.layer1_omitted) == 0
    assert len(result.layer2_omitted) == 0
    assert len(result.ambiguous_records) == 0


def test_layer1_duplicate_page_and_diverse_boundary_overlap() -> None:
    raw = "\n".join(
        [
            "Type\tDetails\tAmount\tDate",
            "Survey\tSurvey Completion - Survey for you!\t130 Points\tDec 5",
            "Survey\tSurvey Completion - Survey for you!\t98 Points\tDec 5",
            "Gift\tSurvey not a match\t2 Points\tDec 5",
            # Duplicate page repeated:
            "Type\tDetails\tAmount\tDate",
            "Survey\tSurvey Completion - Survey for you!\t130 Points\tDec 5",
            "Survey\tSurvey Completion - Survey for you!\t98 Points\tDec 5",
            "Gift\tSurvey not a match\t2 Points\tDec 5",
            # Page 2 with diverse 2-row boundary overlap (98 pts + Gift 2pts) + 1 older row:
            "Type\tDetails\tAmount\tDate",
            "Survey\tSurvey Completion - Survey for you!\t98 Points\tDec 5",
            "Gift\tSurvey not a match\t2 Points\tDec 5",
            "Poll\tPoll Completion - Favorite season?\t5 Points\tDec 5",
        ]
    )
    parsed = parse_raw_transactions(raw, anchor_date=date(2026, 12, 4))
    result = deduplicate_batch(parsed, existing=[])

    assert len(result.layer1_omitted) == 5
    assert len(result.new_records) == 4
    assert [r.puntos for r in result.new_records] == [5, 2, 98, 130]


def test_layer1_homogeneous_boundary_across_page_break_not_silently_omitted() -> None:
    raw = "\n".join(
        [
            "Type\tDetails\tAmount\tDate",
            "Survey\tSurvey Completion - Survey for you!\t105 Points\tDec 5",
            "Gift\tSurvey not a match\t2 Points\tDec 5",
            "Gift\tSurvey not a match\t2 Points\tDec 5",
            "Type\tDetails\tAmount\tDate",
            "Gift\tSurvey not a match\t2 Points\tDec 5",
            "Gift\tSurvey not a match\t2 Points\tDec 5",
            "Survey\tSurvey Completion - Survey for you!\t80 Points\tDec 5",
        ]
    )
    parsed = parse_raw_transactions(raw, anchor_date=date(2026, 12, 4))
    result = deduplicate_batch(parsed, existing=[])

    assert len(result.layer1_omitted) == 0
    assert len(result.ambiguous_records) == 2
    assert len(result.new_records) == 4


def test_layer2_diverse_tail_anchor_trims_overlap_and_inserts_newer_same_day() -> None:
    existing = [
        _make_stored(2, date(2026, 12, 4), "Poll", "Poll Completion - Home?", 5),
        _make_stored(3, date(2026, 12, 4), "Survey", "Survey Completion - Survey for you!", 105),
        _make_stored(4, date(2026, 12, 4), "Gift", "Survey not a match", 2),
    ]
    raw = "\n".join(
        [
            "Survey\tSurvey Completion - Survey for you!\t90 Points\tDec 5",
            "Survey\tSurvey Completion - Survey for you!\t75 Points\tDec 4",
            "Gift\tSurvey not a match\t2 Points\tDec 4",
            "Survey\tSurvey Completion - Survey for you!\t105 Points\tDec 4",
        ]
    )
    parsed = parse_raw_transactions(raw, anchor_date=date(2026, 12, 4))
    result = deduplicate_batch(parsed, existing)

    assert result.strategy_used == "tail_anchor"
    assert len(result.layer2_omitted) == 2
    assert len(result.ambiguous_records) == 0
    assert [(r.fecha, r.puntos) for r in result.new_records] == [
        (date(2026, 12, 4), 75),
        (date(2026, 12, 5), 90),
    ]


def test_layer2_real_2026_12_04_homogeneous_tail_routes_to_ambiguous() -> None:
    """PM Correction #3: Real 2026-12-04 tail (3 Gift 2pts) receiving 2 new Gift 2pts."""
    surv_det = "Survey Completion - Survey for you!"
    existing = [
        _make_stored(244, date(2026, 12, 4), "Survey", surv_det, 105),
        _make_stored(245, date(2026, 12, 4), "Gift", "Survey not a match", 2),
        _make_stored(246, date(2026, 12, 4), "Gift", "Survey not a match", 2),
        _make_stored(247, date(2026, 12, 4), "Gift", "Survey not a match", 2),
    ]
    raw = "\n".join(
        [
            "Gift\tSurvey not a match\t2 Points\tDec 4",
            "Gift\tSurvey not a match\t2 Points\tDec 4",
        ]
    )
    parsed = parse_raw_transactions(raw, anchor_date=date(2026, 12, 4))
    result = deduplicate_batch(parsed, existing)

    assert result.strategy_used == "homogeneous_anchor"
    assert len(result.layer2_omitted) == 0
    assert len(result.new_records) == 0
    assert len(result.ambiguous_records) == 2
    assert result.ambiguous_reason is not None
    assert "homogénea" in result.ambiguous_reason


def test_layer2_multiset_fallback_for_weak_1row_anchor_and_isolated_block() -> None:
    existing = [
        _make_stored(2, date(2026, 12, 4), "Survey", "Survey Completion - Survey for you!", 105),
        _make_stored(3, date(2026, 12, 4), "Gift", "Survey not a match", 2),
    ]
    # 1-row overlap + 1 unseen survey (L == 1 < 2 -> multiset_fallback)
    raw = (
        "Survey\tSurvey Completion - Survey for you!\t88 Points\tDec 4\n"
        "Gift\tSurvey not a match\t2 Points\tDec 4\n"
    )
    parsed = parse_raw_transactions(raw, anchor_date=date(2026, 12, 4))
    result = deduplicate_batch(parsed, existing)

    assert result.strategy_used == "multiset_fallback"
    assert len(result.layer2_omitted) == 1
    assert len(result.ambiguous_records) == 1
    assert result.ambiguous_records[0].puntos == 88


def test_canonical_key_matches_rejected_pending_against_stored_reversal() -> None:
    """Already classified Rejected (Reversión) in Excel matches raw Rejected in anchor."""
    existing = [
        _make_stored(134, date(2026, 11, 30), "Gift", "Survey not a match", 2),
        _make_stored(
            135,
            date(2026, 11, 30),
            "Survey",
            "Survey Completion - Survey for you! - Taken On Nov 26",
            68,
            estado=TransactionStatus.REJECTED_REVERSAL,
        ),
    ]
    raw = (
        "Survey\tSurvey Completion - Survey for you!\t105 Points\tNov 30\n"
        "Rejected\tSurvey\tSurvey Completion - Survey for you!\n"
        "Taken On Nov 26\t68 Points\tNov 30 info-blue\n"
        "Gift\tSurvey not a match\t2 Points\tNov 30\n"
    )
    parsed = parse_raw_transactions(raw, anchor_date=date(2026, 11, 30))
    result = deduplicate_batch(parsed, existing)

    assert result.strategy_used == "tail_anchor"
    assert len(result.layer2_omitted) == 2
    assert len(result.new_records) == 1
    assert result.new_records[0].puntos == 105
