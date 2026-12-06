"""Unit tests for raw Branded Surveys parsing, multiline stitching, and year/leap-year safety."""

from __future__ import annotations

from datetime import date
from decimal import Decimal

import pytest

from branded_tracker.models import TransactionStatus
from branded_tracker.parser import (
    ParseError,
    infer_taken_on_date,
    infer_transaction_date,
    parse_raw_transactions,
)


def test_parse_mixed_separators_tabs_spaces_and_artifacts() -> None:
    raw = (
        "\ufeffType\tDetails\tAmount\tDate\n"
        "\n"
        "Approved\tSurvey\tSurvey Completion - Survey for you!\t105 Points\tDec 4 info-blue\n"
        "Approved   Gift   Survey not a match   2 Points   Dec 4\n"
        "Survey OQ  Over Quota\u00a0Reward   3 pts   Dec 3 info_outline\n"
        "Profile Survey Extended Health Profile 10 Points Dec 2\n"
    )
    records = parse_raw_transactions(raw, anchor_date=date(2026, 12, 4))

    assert len(records) == 4
    assert records[0].tipo == "Survey"
    assert records[0].puntos == 105
    assert records[0].fecha == date(2026, 12, 4)
    assert "info-blue" not in records[0].detalles

    assert records[1].tipo == "Gift"
    assert records[1].puntos == 2
    assert records[1].detalles == "Survey not a match"

    assert records[2].tipo == "Survey OQ"
    assert records[2].puntos == 3
    assert records[2].detalles == "Over Quota Reward"

    assert records[3].tipo == "Profile Survey"
    assert records[3].puntos == 10
    assert records[3].fecha == date(2026, 12, 2)


def test_multiline_rejected_split_mid_details_tabs_and_spaces() -> None:
    """Audit Fix #2: Verify literal multiline Rejected stitching before column extraction."""
    raw_tabs = (
        "Rejected\tSurvey\tSurvey Completion - Survey for you!\n"
        "Taken On Nov 26\t68 Points\tNov 30 info-blue"
    )
    parsed_tabs = parse_raw_transactions(raw_tabs, anchor_date=date(2026, 12, 4))
    assert len(parsed_tabs) == 1
    rec_t = parsed_tabs[0]
    assert rec_t.estado == TransactionStatus.REJECTED_PENDING
    assert rec_t.tipo == "Survey"
    assert rec_t.detalles == "Survey Completion - Survey for you! - Taken On Nov 26"
    assert rec_t.puntos == 68
    assert rec_t.fecha == date(2026, 11, 30)
    assert rec_t.taken_on_date == date(2026, 11, 26)

    raw_spaces_with_isolated_artifact = (
        "Rejected   Survey   Survey Completion - Survey for you!\n"
        "info-blue\n"
        "Taken On Nov 26   68 Points   Nov 30 info-blue\n"
    )
    parsed_spaces = parse_raw_transactions(
        raw_spaces_with_isolated_artifact,
        anchor_date=date(2026, 12, 4),
    )
    assert len(parsed_spaces) == 1
    rec_s = parsed_spaces[0]
    assert rec_s.canonical_key() == rec_t.canonical_key()
    assert rec_s.taken_on_date == date(2026, 11, 26)
    assert rec_s.puntos == 68
    assert rec_s.fecha == date(2026, 11, 30)


def test_multiline_taken_on_when_amount_and_date_were_on_first_line() -> None:
    raw = (
        "Rejected\tSurvey\tSurvey Completion - Survey for you!\t68 Points\tNov 30\n"
        "Taken On Nov 26\n"
    )
    records = parse_raw_transactions(raw, anchor_date=date(2026, 12, 1))
    assert len(records) == 1
    assert records[0].detalles == "Survey Completion - Survey for you! - Taken On Nov 26"
    assert records[0].puntos == 68
    assert records[0].fecha == date(2026, 11, 30)
    assert records[0].taken_on_date == date(2026, 11, 26)


def test_repeated_headers_increment_block_index() -> None:
    raw = (
        "Type\tDetails\tAmount\tDate\n"
        "Approved\tSurvey\tSurvey #1\t100 Points\tDec 5\n"
        "Approved\tGift\tSurvey not a match\t2 Points\tDec 5\n"
        "   status   type   details   points   date   \n"
        "Approved\tGift\tSurvey not a match\t2 Points\tDec 4\n"
        "Date   Status   Type   Details   Amount   Date\n"
        "Approved\tPoll\tDaily Poll\t5 Points\tDec 4\n"
    )
    records = parse_raw_transactions(raw, anchor_date=date(2026, 12, 5))
    assert [r.block_index for r in records] == [0, 0, 1, 2]


def test_leaderboard_details_with_embedded_date_ranges() -> None:
    raw = (
        "Approved\tLeaderboard\t"
        "Leaderboard Weekly Winner (November 23rd, 2026 - November 29th, 2026)\t"
        "300 Points\tNov 30"
    )
    records = parse_raw_transactions(raw, anchor_date=date(2026, 12, 1))
    assert len(records) == 1
    assert records[0].tipo == "Leaderboard"
    assert (
        records[0].detalles
        == "Leaderboard Weekly Winner (November 23rd, 2026 - November 29th, 2026)"
    )
    assert records[0].puntos == 300
    assert records[0].fecha == date(2026, 11, 30)


def test_year_crossover_forward_and_backward() -> None:
    # Ascending crossover Dec -> Jan
    raw_asc = (
        "Approved\tSurvey\tStudy A\t80 Points\tDec 30\n"
        "Approved\tSurvey\tStudy B\t90 Points\tJan 2\n"
    )
    asc_records = parse_raw_transactions(raw_asc, anchor_date=date(2026, 12, 28))
    assert [r.fecha for r in asc_records] == [date(2026, 12, 30), date(2027, 1, 2)]

    # Descending Branded Surveys paste starting in Jan 2027 and overlapping Dec 2026
    raw_desc = (
        "Approved\tSurvey\tStudy Newest\t110 Points\tJan 3\n"
        "Approved\tSurvey\tStudy Jan2\t90 Points\tJan 2\n"
        "Approved\tGift\tSurvey not a match\t2 Points\tDec 30\n"
    )
    desc_records = parse_raw_transactions(raw_desc, anchor_date=date(2026, 12, 29))
    assert [r.fecha for r in desc_records] == [
        date(2027, 1, 3),
        date(2027, 1, 2),
        date(2026, 12, 30),
    ]


def test_leap_year_feb_29_guards() -> None:
    """Audit Fix #4a: Verify Feb 29 never raises ValueError across non-leap anchors."""
    # Anchor in 2025 (adjacent to leap year 2024)
    assert infer_transaction_date("Feb 29", date(2025, 1, 10)) == date(2024, 2, 29)
    # Anchor in 2026 (>1 year away from 2024 and 2028 -> fallback window resolves valid leap year)
    resolved_from_2026 = infer_transaction_date("Feb 29", date(2026, 6, 1))
    assert resolved_from_2026 in (date(2024, 2, 29), date(2028, 2, 29))
    # Anchor in leap year 2028
    assert infer_transaction_date("Feb 29", date(2028, 3, 1)) == date(2028, 2, 29)

    # Taken On Feb 29 when rejection arrives in non-leap year 2025
    assert infer_taken_on_date("Feb 29", date(2025, 3, 5)) == date(2024, 2, 29)
    assert infer_taken_on_date("Feb 29, 2024", date(2025, 3, 5)) == date(2024, 2, 29)

    # Full raw parse with Taken On Feb 29 in a non-leap year
    raw = "Rejected\tSurvey\tLeap Study\nTaken On Feb 29\t75 Points\tMar 2"
    parsed = parse_raw_transactions(raw, anchor_date=date(2025, 3, 2))
    assert parsed[0].fecha == date(2025, 3, 2)
    assert parsed[0].taken_on_date == date(2024, 2, 29)

    # Invalid calendar day like Feb 30 must still fail cleanly
    with pytest.raises(ValueError, match="Día inválido"):
        infer_transaction_date("Feb 30", date(2024, 3, 1))


def test_explicit_date_formats_withdrawals_and_trailing_status() -> None:
    raw = (
        "Withdrawal\tPayPal Cashout\t-$32.73\t2026-12-05\tApproved\n"
        "Withdrawal\tVirtual Visa\t$-15.50\t12/06/2026\n"
        "Withdrawal\tDirect Transfer\t-1200 Points\t12/07/26\n"
        "Survey\tNegative Points Reversal\t-68 Points\tDec 8, 2026\n"
    )
    records = parse_raw_transactions(raw, anchor_date=date(2026, 12, 4))
    assert len(records) == 4

    assert records[0].retiro_usd == Decimal("32.73")
    assert records[0].puntos is None
    assert records[0].fecha == date(2026, 12, 5)
    assert records[0].estado == TransactionStatus.APPROVED

    assert records[1].retiro_usd == Decimal("15.50")
    assert records[1].fecha == date(2026, 12, 6)

    assert records[2].retiro_usd == Decimal("12.00")
    assert records[2].fecha == date(2026, 12, 7)

    # Negative points stored as positive int with REJECTED_PENDING status
    assert records[3].puntos == 68
    assert records[3].estado == TransactionStatus.REJECTED_PENDING


@pytest.mark.parametrize(
    ("bad_raw", "expected_msg"),
    [
        ("Taken On Nov 26\t68 Points\tNov 30", "continuación 'Taken On' sin transacción"),
        ("Pending\tSurvey\tIn Review\t50 Points\tDec 4", "Pending"),
        ("Approved\tSurvey\tZero Study\t0 Points\tDec 4", "no pueden ser 0"),
        ("Approved\tSurvey\tMissing Date\t50 Points", "columna de Fecha"),
        ("Approved\tSurvey without amount\tDec 4", "Monto/Puntos"),
        ("UnknownSingleWordOnly\t50 Points\tDec 4", "Tipo de transacción"),
    ],
)
def test_parser_rejects_malformed_inputs(bad_raw: str, expected_msg: str) -> None:
    with pytest.raises(ParseError, match=expected_msg):
        parse_raw_transactions(bad_raw, anchor_date=date(2026, 12, 4))
