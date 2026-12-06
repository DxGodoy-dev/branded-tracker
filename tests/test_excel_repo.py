"""Unit tests for excel_repo.py: migration, acyclic Google Sheets formulas, and 0-row cuts."""

from __future__ import annotations

import re
from datetime import date
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from branded_tracker.excel_repo import (
    SHEET_RESUMEN,
    SHEET_TRANSACCIONES,
    append_transactions,
    audit_workbook,
    close_pending_cut,
    load_workbook_state,
    save_workbook_state,
)
from branded_tracker.models import StoredTransaction, TransactionStatus


def test_migration_strips_padding_creates_backup_and_preserves_data(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    backup_dir = tmp_path / ".backups"
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))

    assert len(txs) == 25
    assert [(c.corte, c.tasa) for c in cuts] == [
        ("Corte 1 (Pagado)", Decimal("0.50")),
        ("Corte 2 (Pendiente)", Decimal("0.50")),
    ]

    backup_created = save_workbook_state(legacy_workbook_path, backup_dir, txs, cuts)
    assert backup_created is not None
    assert backup_created.exists()

    report = audit_workbook(legacy_workbook_path, Decimal("0.55"), platform_balance_pts=1532)
    assert report.schema_migrated is True
    assert report.formula_errors == ()
    assert report.unclassified_rows == ()
    assert report.structural_warnings == ()
    assert report.balance_diff_pts == 0

    wb = openpyxl.load_workbook(legacy_workbook_path, data_only=False)
    try:
        ws_tx = wb[SHEET_TRANSACCIONES]
        ws_res = wb[SHEET_RESUMEN]
        assert ws_tx.max_row == 26
        assert ws_res["D9"].value == "=-O4*100"
        assert ws_res["D12"].value == "=M4"
    finally:
        wb.close()


def test_no_circular_dependency_in_transacciones_j_and_resumen_k(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    """PM Correction #1: Transacciones!J never spans row t & Resumen!K is decoupled."""
    backup_dir = tmp_path / ".backups"
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    save_workbook_state(legacy_workbook_path, backup_dir, txs, cuts)

    range_re = re.compile(r"'Resumen de Cortes y Pagos'!\$[AJ]\$2:\$[AJ]\$(\d+)")

    # Phase A: 2 cuts -> Acumulado Total is at row t = 4 -> upper bound MUST be 3
    wb1 = openpyxl.load_workbook(legacy_workbook_path, data_only=False)
    try:
        ws_tx1 = wb1[SHEET_TRANSACCIONES]
        ws_res1 = wb1[SHEET_RESUMEN]
        assert ws_res1["A4"].value == "Acumulado Total"

        for r in range(2, ws_tx1.max_row + 1):
            j_formula = str(ws_tx1.cell(row=r, column=10).value)
            bounds = [int(x) for x in range_re.findall(j_formula)]
            assert bounds == [3, 3], f"Row {r} bound {bounds} must strictly equal t-1=3"

        for r in (2, 3):
            k_formula = str(ws_res1.cell(row=r, column=11).value)
            assert k_formula == f"=(I{r}/100)*J{r}"
            assert "Transacciones" not in k_formula
    finally:
        wb1.close()

    # Phase B: Close Corte 2 -> Corte 3 added -> Acumulado Total moves to t = 5 -> bound = 4
    close_pending_cut(
        legacy_workbook_path,
        backup_dir,
        "Corte 2 (Pendiente)",
        Decimal("24.15"),
        Decimal("0.55"),
    )

    wb2 = openpyxl.load_workbook(legacy_workbook_path, data_only=False)
    try:
        ws_tx2 = wb2[SHEET_TRANSACCIONES]
        ws_res2 = wb2[SHEET_RESUMEN]
        assert ws_res2["A5"].value == "Acumulado Total"

        for r in range(2, ws_tx2.max_row + 1):
            j_formula = str(ws_tx2.cell(row=r, column=10).value)
            bounds = [int(x) for x in range_re.findall(j_formula)]
            assert bounds == [4, 4], f"Row {r} bound {bounds} must regenerate to t-1=4"

        for r in (2, 3, 4):
            k_formula = str(ws_res2.cell(row=r, column=11).value)
            assert k_formula == f"=(I{r}/100)*J{r}"
            assert "Transacciones" not in k_formula
    finally:
        wb2.close()

    # Verify audit_workbook catches circular bound if manually corrupted to reach row t = 5
    wb_corrupt = openpyxl.load_workbook(legacy_workbook_path, data_only=False)
    wb_corrupt[SHEET_TRANSACCIONES]["J2"].value = (
        "=IFERROR((I2/100)*INDEX('Resumen de Cortes y Pagos'!$J$2:$J$5,"
        "MATCH(K2,'Resumen de Cortes y Pagos'!$A$2:$A$5,0)),0)"
    )
    wb_corrupt.save(legacy_workbook_path)
    wb_corrupt.close()

    bad_report = audit_workbook(legacy_workbook_path, Decimal("0.55"))
    assert any("circular" in err.lower() for err in bad_report.formula_errors)


def test_zero_row_newly_opened_cut_persists_and_blocks_empty_close(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    """PM Correction #4: Resumen preserves 0-row Corte 3 (55%), and empty close is blocked."""
    backup_dir = tmp_path / ".backups"
    close_pending_cut(
        legacy_workbook_path,
        backup_dir,
        "Corte 2 (Pendiente)",
        Decimal("25.00"),
        Decimal("0.55"),
    )

    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    assert [(c.corte, c.pagado, c.tasa) for c in cuts] == [
        ("Corte 1 (Pagado)", True, Decimal("0.50")),
        ("Corte 2 (Pagado)", True, Decimal("0.50")),
        ("Corte 3 (Pendiente)", False, Decimal("0.55")),
    ]
    assert all(tx.corte != "Corte 3 (Pendiente)" for tx in txs)

    with pytest.raises(ValueError, match="0 transacciones"):
        close_pending_cut(
            legacy_workbook_path,
            backup_dir,
            "Corte 3 (Pendiente)",
            Decimal("10.00"),
            Decimal("0.55"),
        )

    new_tx = StoredTransaction(
        row_number=len(txs) + 2,
        fecha=date(2026, 12, 5),
        estado=TransactionStatus.APPROVED,
        tipo="Survey",
        detalles="Survey Completion - Survey for you!",
        puntos=200,
        retiro_usd=None,
        corte="Corte 3 (Pendiente)",
        pago_corte_usd=None,
    )
    append_transactions(legacy_workbook_path, backup_dir, [new_tx], cuts)
    tmp_leftovers = list(tmp_path.glob("*.tmp")) + list(tmp_path.glob(".*.tmp"))
    assert tmp_leftovers == []
