"""Unit tests for excel_repo.py: migration, acyclic Google Sheets formulas, and 0-row cuts."""

from __future__ import annotations

import json
import re
import shutil
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from branded_tracker.excel_repo import (
    SHEET_RESUMEN,
    SHEET_TRANSACCIONES,
    append_transactions,
    audit_workbook,
    build_transacciones_formulas,
    close_pending_cut,
    load_workbook_state,
    save_workbook_state,
    sync_workbook_copy,
)
from branded_tracker.models import (
    CutRateInfo,
    StoredTransaction,
    TransactionStatus,
    load_app_config,
)


def test_migration_strips_padding_creates_backup_and_preserves_data(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    backup_dir = tmp_path / ".backups"
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))

    assert len(txs) == 25
    assert [(c.corte, c.tasa, c.fecha_inicio, c.fecha_cierre) for c in cuts] == [
        ("Corte 1 (Pagado)", Decimal("0.50"), date(2026, 11, 2), date(2026, 11, 28)),
        ("Corte 2 (Pendiente)", Decimal("0.50"), date(2026, 11, 28), None),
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
        assert ws_res.max_column == 18
        assert ws_res.freeze_panes == "D2"
        assert isinstance(ws_res["B2"].value, (date, datetime))
        assert ws_res["B2"].value.strftime("%Y-%m-%d") == "2026-11-02"
        assert ws_res["C2"].value.strftime("%Y-%m-%d") == "2026-11-28"
        assert ws_res["B3"].value.strftime("%Y-%m-%d") == "2026-11-28"
        assert ws_res["C3"].value == "En curso"
        assert ws_res["B4"].value == "—"
        assert ws_res["C4"].value == "—"
        assert ws_res["D9"].value == "=-Q4*100"
        assert ws_res["D12"].value == "=O4"
        for sname in wb.sheetnames:
            ws_any = wb[sname]
            for r in range(1, ws_any.max_row + 1):
                for c in range(1, ws_any.max_column + 1):
                    v = ws_any.cell(row=r, column=c).value
                    if isinstance(v, str):
                        assert "_xlfn." not in v.lower()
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

    range_re = re.compile(r"'Resumen de Cortes y Pagos'!\$[AL]\$2:\$[AL]\$(\d+)")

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
            m_formula = str(ws_res1.cell(row=r, column=13).value)
            assert m_formula == f"=(K{r}/100)*L{r}"
            assert "Transacciones" not in m_formula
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
            m_formula = str(ws_res2.cell(row=r, column=13).value)
            assert m_formula == f"=(K{r}/100)*L{r}"
            assert "Transacciones" not in m_formula
    finally:
        wb2.close()

    # Verify audit_workbook catches circular bound if manually corrupted to reach row t = 5
    wb_corrupt = openpyxl.load_workbook(legacy_workbook_path, data_only=False)
    wb_corrupt[SHEET_TRANSACCIONES]["J2"].value = (
        "=IFERROR((I2/100)*INDEX('Resumen de Cortes y Pagos'!$L$2:$L$5,"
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
    assert [(c.corte, c.pagado, c.tasa, c.fecha_inicio, c.fecha_cierre) for c in cuts] == [
        ("Corte 1 (Pagado)", True, Decimal("0.50"), date(2026, 11, 2), date(2026, 11, 28)),
        ("Corte 2 (Pagado)", True, Decimal("0.50"), date(2026, 11, 28), date(2026, 12, 4)),
        ("Corte 3 (Pendiente)", False, Decimal("0.55"), date(2026, 12, 4), None),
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


def test_migration_from_16col_v01_workbook_to_18col_preserves_rates_and_empty_cuts(
    tmp_path: Path,
) -> None:
    """Migrate a 16-column v0.1 workbook (with Tasa Comisión in J & empty Corte 3) to 18 cols."""
    v01_path = tmp_path / "v01_16col.xlsx"
    backup_dir = tmp_path / ".backups"
    wb = openpyxl.Workbook()
    ws_tx = wb.active
    assert ws_tx is not None
    ws_tx.title = SHEET_TRANSACCIONES
    ws_diario = wb.create_sheet("Desglose Diario")
    ws_res = wb.create_sheet(SHEET_RESUMEN)

    ws_tx.append(
        [
            "Fecha",
            "Estado",
            "Tipo",
            "Detalles",
            "Puntos",
            "Retiro (USD)",
            "Categoría",
            "¿Cuenta para Trabajador?",
            "Puntos Base Trabajador",
            "Comisión (USD)",
            "Corte",
            "Pago de Corte (USD)",
        ]
    )
    ws_tx.append(
        [
            date(2026, 11, 20),
            "Approved",
            "Survey",
            "Survey Completion",
            1000,
            None,
            '=IF(C2="Survey","Encuesta","Otro")',
            '=IF(B2="Approved","Sí","No")',
            '=IF(H2="Sí",E2,0)',
            "=IFERROR((I2/100)*INDEX('Resumen de Cortes y Pagos'!$J$2:$J$3,"
            "MATCH(K2,'Resumen de Cortes y Pagos'!$A$2:$A$3,0)),0)",
            "Corte 1 (Pagado)",
            Decimal("5.00"),
        ]
    )
    ws_tx.append(
        [
            date(2026, 11, 25),
            "Approved",
            "Survey",
            "Survey Completion",
            500,
            None,
            '=IF(C3="Survey","Encuesta","Otro")',
            '=IF(B3="Approved","Sí","No")',
            '=IF(H3="Sí",E3,0)',
            "=IFERROR((I3/100)*INDEX('Resumen de Cortes y Pagos'!$J$2:$J$3,"
            "MATCH(K3,'Resumen de Cortes y Pagos'!$A$2:$A$3,0)),0)",
            "Corte 2 (Pagado)",
            Decimal("2.50"),
        ]
    )

    ws_diario.append(["Fecha", "Corte"])
    ws_res.append(
        [
            "Corte",
            "Registros",
            "Pts Aprobados Brutos",
            "Reversiones (Pts)",
            "Producción Neta (Pts)",
            "Producción Neta (USD)",
            "Bonos Semanales y Ranking (Pts)",
            "Rechazadas Sin Crédito (Pts)",
            "Base Neta Trabajador (Pts)",
            "Tasa Comisión",
            "Comisión Calculada (USD)",
            "Pago Real de Corte (USD)",
            "Bono Motivacional / Extra Otorgado (USD)",
            "Saldo Pendiente Trabajador (USD)",
            "Retiros Realizados (USD)",
            "Ganancia Neta Propia (USD)",
        ]
    )
    for r, label, rate in (
        (2, "Corte 1 (Pagado)", Decimal("0.50")),
        (3, "Corte 2 (Pagado)", Decimal("0.50")),
        (4, "Corte 3 (Pendiente)", Decimal("0.60")),
    ):
        ws_res.cell(row=r, column=1, value=label)
        ws_res.cell(row=r, column=10, value=rate)
        ws_res.cell(row=r, column=11, value=f"=(I{r}/100)*J{r}")
    ws_res.cell(row=5, column=1, value="Acumulado Total")
    wb.save(v01_path)
    wb.close()

    pre_audit = audit_workbook(v01_path, Decimal("0.55"))
    assert pre_audit.schema_migrated is False
    assert pre_audit.formula_errors == ()
    assert any("16 columnas" in w for w in pre_audit.structural_warnings)

    txs, cuts = load_workbook_state(v01_path, Decimal("0.55"))
    assert [(c.corte, c.tasa, c.fecha_inicio, c.fecha_cierre) for c in cuts] == [
        ("Corte 1 (Pagado)", Decimal("0.50"), date(2026, 11, 20), date(2026, 11, 20)),
        ("Corte 2 (Pagado)", Decimal("0.50"), date(2026, 11, 25), date(2026, 11, 25)),
        ("Corte 3 (Pendiente)", Decimal("0.60"), date(2026, 11, 25), None),
    ]

    save_workbook_state(v01_path, backup_dir, txs, cuts)
    post_audit = audit_workbook(v01_path, Decimal("0.55"))
    assert post_audit.schema_migrated is True
    assert post_audit.formula_errors == ()
    assert post_audit.structural_warnings == ()


def test_close_pending_cut_manual_close_date_and_validation(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    backup_dir = tmp_path / ".backups"

    # Reject close date before last transaction date (2026-12-04)
    with pytest.raises(ValueError, match="última transacción"):
        close_pending_cut(
            legacy_workbook_path,
            backup_dir,
            "Corte 2 (Pendiente)",
            Decimal("24.15"),
            Decimal("0.55"),
            fecha_cierre=date(2026, 12, 3),
        )

    # Reject close date before cut start date (2026-11-28)
    with pytest.raises(ValueError, match="fecha de inicio"):
        close_pending_cut(
            legacy_workbook_path,
            backup_dir,
            "Corte 2 (Pendiente)",
            Decimal("24.15"),
            Decimal("0.55"),
            fecha_cierre=date(2026, 11, 27),
        )

    # Valid manual close date >= max(tx.fecha) propagates to Corte 3 Fecha Inicio
    close_pending_cut(
        legacy_workbook_path,
        backup_dir,
        "Corte 2 (Pendiente)",
        Decimal("24.15"),
        Decimal("0.55"),
        fecha_cierre=date(2026, 12, 5),
    )
    _, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    assert cuts[1].fecha_cierre == date(2026, 12, 5)
    assert cuts[2].fecha_inicio == date(2026, 12, 5)
    assert cuts[2].fecha_cierre is None


def test_audit_workbook_rejects_xlfn_inverted_dates_and_allows_empty_corte1(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    backup_dir = tmp_path / ".backups"
    txs, cuts = load_workbook_state(legacy_workbook_path, Decimal("0.55"))
    save_workbook_state(legacy_workbook_path, backup_dir, txs, cuts)

    # 1. Corrupt B2 with _xlfn.MINIFS -> audit catches both _xlfn. and formula in Fecha Inicio
    wb = openpyxl.load_workbook(legacy_workbook_path, data_only=False)
    wb[SHEET_RESUMEN]["B2"].value = '=_xlfn.MINIFS(Transacciones!A:A,Transacciones!K:K,"Corte 1")'
    wb.save(legacy_workbook_path)
    wb.close()
    bad_xlfn = audit_workbook(legacy_workbook_path, Decimal("0.55"))
    assert any("_xlfn." in err for err in bad_xlfn.formula_errors)

    # 2. Restore B2 and invert B2 > C2 -> audit catches inverted range
    save_workbook_state(legacy_workbook_path, backup_dir, txs, cuts)
    wb2 = openpyxl.load_workbook(legacy_workbook_path, data_only=False)
    wb2[SHEET_RESUMEN]["B2"].value = date(2026, 11, 29)
    wb2.save(legacy_workbook_path)
    wb2.close()
    bad_dates = audit_workbook(legacy_workbook_path, Decimal("0.55"))
    assert any("posterior a Fecha Cierre" in err for err in bad_dates.formula_errors)

    # 3. Empty Corte 1 (Pendiente) with fecha_inicio=None is valid in audit_workbook
    empty_path = tmp_path / "empty_corte1.xlsx"
    empty_cuts = [CutRateInfo("Corte 1 (Pendiente)", 1, False, Decimal("0.55"), None, None)]
    save_workbook_state(empty_path, backup_dir, [], empty_cuts)
    empty_audit = audit_workbook(empty_path, Decimal("0.55"))
    assert empty_audit.schema_migrated is True
    assert empty_audit.formula_errors == ()
    assert build_transacciones_formulas(2, 2)[3].startswith("=IFERROR")


def test_load_app_config_sync_copy_path_variants(tmp_path: Path) -> None:
    # 1. Missing sync_copy_path -> None (legacy compatibility)
    cfg_missing = tmp_path / "cfg_missing.json"
    cfg_missing.write_text(json.dumps({"excel_path": "Control.xlsx"}), encoding="utf-8")
    assert load_app_config(cfg_missing).sync_copy_path is None

    # 2. null or blank string -> None
    for raw_val in (None, "", "   "):
        cfg_null = tmp_path / "cfg_null.json"
        cfg_null.write_text(json.dumps({"sync_copy_path": raw_val}), encoding="utf-8")
        assert load_app_config(cfg_null).sync_copy_path is None

    # 3. Relative path resolves against config.json directory
    cfg_rel = tmp_path / "cfg_rel.json"
    cfg_rel.write_text(json.dumps({"sync_copy_path": "drive_sync"}), encoding="utf-8")
    assert load_app_config(cfg_rel).sync_copy_path == tmp_path.resolve() / "drive_sync"

    # 4. Absolute path preserved & ~ expanded
    abs_target = tmp_path / "abs_drive"
    cfg_abs = tmp_path / "cfg_abs.json"
    cfg_abs.write_text(json.dumps({"sync_copy_path": str(abs_target)}), encoding="utf-8")
    assert load_app_config(cfg_abs).sync_copy_path == abs_target

    cfg_tilde = tmp_path / "cfg_tilde.json"
    cfg_tilde.write_text(json.dumps({"sync_copy_path": "~/DriveSync"}), encoding="utf-8")
    assert load_app_config(cfg_tilde).sync_copy_path == Path.home() / "DriveSync"

    # 5. Invalid non-string type raises ValueError
    for bad_val in (123, True, ["a"]):
        cfg_bad = tmp_path / "cfg_bad.json"
        cfg_bad.write_text(json.dumps({"sync_copy_path": bad_val}), encoding="utf-8")
        with pytest.raises(ValueError, match="sync_copy_path inválido"):
            load_app_config(cfg_bad)


def test_sync_workbook_copy_guards_and_fuse_fallback(
    legacy_workbook_path: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source_bytes = legacy_workbook_path.read_bytes()

    # 1. Disabled when sync_copy_path is None
    assert sync_workbook_copy(legacy_workbook_path, None) is None

    # 2. Existing directory -> writes dest / source.name
    dir_target = tmp_path / "drive_dir"
    dir_target.mkdir()
    res_dir = sync_workbook_copy(legacy_workbook_path, dir_target)
    assert res_dir is not None
    assert res_dir.synced is True
    assert res_dir.destination == dir_target / legacy_workbook_path.name
    assert res_dir.destination.read_bytes() == source_bytes

    # 3. Explicit .xlsx file path -> writes exact filename
    file_target = dir_target / "Copia_Drive.xlsx"
    res_file = sync_workbook_copy(legacy_workbook_path, file_target)
    assert res_file is not None
    assert res_file.synced is True
    assert res_file.destination == file_target
    assert file_target.read_bytes() == source_bytes

    # 4. Missing directory (unmounted Drive) -> synced=False and NEVER creates folders
    missing_mount = tmp_path / "mnt" / "chromeos" / "GoogleDrive" / "MyDrive"
    res_missing = sync_workbook_copy(legacy_workbook_path, missing_mount)
    assert res_missing is not None
    assert res_missing.synced is False
    assert res_missing.warning is not None
    assert "no existe o no está montado" in res_missing.warning
    assert not (tmp_path / "mnt").exists()

    # 5. Self-copy guard (both direct file and parent directory)
    res_self_file = sync_workbook_copy(legacy_workbook_path, legacy_workbook_path)
    assert res_self_file is not None
    assert res_self_file.synced is False
    assert res_self_file.warning is not None
    assert "sobrescribirse a sí mismo" in res_self_file.warning

    res_self_dir = sync_workbook_copy(legacy_workbook_path, legacy_workbook_path.parent)
    assert res_self_dir is not None
    assert res_self_dir.synced is False

    # 6. FUSE/9p fallback: os.replace raises PermissionError -> fallback copyfile succeeds, no .tmp
    fallback_dir = tmp_path / "fuse_mount"
    fallback_dir.mkdir()

    def _fail_replace(_src: Path | str, _dst: Path | str) -> None:
        raise PermissionError("FUSE/9p rename blocked")

    monkeypatch.setattr("branded_tracker.excel_repo.os.replace", _fail_replace)
    res_fallback = sync_workbook_copy(legacy_workbook_path, fallback_dir)
    assert res_fallback is not None
    assert res_fallback.synced is True
    assert res_fallback.destination == fallback_dir / legacy_workbook_path.name
    assert res_fallback.destination.read_bytes() == source_bytes
    assert list(fallback_dir.glob("*.sync.tmp")) == []

    # 7. Total write failure -> synced=False, no .tmp, source_xlsx untouched byte-for-byte
    def _fail_copyfile(_src: Path | str, _dst: Path | str) -> str:
        raise OSError("Read-only mount")

    monkeypatch.setattr(shutil, "copyfile", _fail_copyfile)
    res_fail = sync_workbook_copy(legacy_workbook_path, fallback_dir)
    assert res_fail is not None
    assert res_fail.synced is False
    assert res_fail.warning is not None
    assert "No se pudo copiar" in res_fail.warning
    assert list(fallback_dir.glob("*.sync.tmp")) == []
    assert legacy_workbook_path.read_bytes() == source_bytes
