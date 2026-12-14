"""Shared pytest fixtures including a faithful self-contained legacy Branded Surveys workbook."""

from __future__ import annotations

import os
from datetime import date
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest


@pytest.fixture(autouse=True)
def _isolate_config_environment(
    tmp_path_factory: pytest.TempPathFactory,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Isolate BRANDED_TRACKER_* env vars and platformdirs paths per test."""
    for env_key in list(os.environ):
        if env_key.upper().startswith("BRANDED_TRACKER_"):
            monkeypatch.delenv(env_key, raising=False)

    xdg_root = tmp_path_factory.mktemp("branded_xdg")
    isolated_config_dir = xdg_root / "config" / "branded-tracker"
    isolated_data_dir = xdg_root / "data" / "branded-tracker"

    def _fake_user_config_path(
        appname: str | None = None,
        appauthor: str | bool | None = None,
    ) -> Path:
        assert appname == "branded-tracker"
        assert appauthor is False
        return isolated_config_dir

    def _fake_user_data_path(
        appname: str | None = None,
        appauthor: str | bool | None = None,
    ) -> Path:
        assert appname == "branded-tracker"
        assert appauthor is False
        return isolated_data_dir

    monkeypatch.setattr("branded_tracker.config.user_config_path", _fake_user_config_path)
    monkeypatch.setattr("branded_tracker.config.user_data_path", _fake_user_data_path)


@pytest.fixture
def legacy_workbook_path(tmp_path: Path) -> Path:
    """Create a legacy 50%-only workbook mirroring Control_Ganancias_Branded_Surveys.xlsx.

    Key ground-truth traits reproduced:
    - 3 tabs: 'Transacciones', 'Desglose Diario', 'Resumen de Cortes y Pagos' (15 cols)
    - Corte 1 (Pagado): Base Trabajador = 4,790 pts ($23.95), Bonos = 123 pts,
      Rejected (Sin crédito) = 69 pts (Taken On Nov 3), Retiros = $20.00, Pago = $26.00
    - Split date 2026-11-28 across Corte 1 (Pagado) and Corte 2 (Pendiente)
    - Corte 2 (Pendiente): Base Trabajador = 4,830 pts ($24.15), Bonos = 662 pts,
      Approved 68-pt Survey on 2026-11-26 + Rejected (Reversión) 68 pts on 2026-11-30,
      Retiros = $68.73, ending on 2026-12-04 with 3 consecutive identical 'Gift 2 Points' rows
    - Theoretical balance = 10,405 - 8,873 = 1,532 pts ($15.32 USD)
    - Google Sheets blank padded rows up to row 1,000 in Transacciones
    """
    xlsx_path = tmp_path / "Control_Ganancias_Branded_Surveys.xlsx"
    wb = openpyxl.Workbook()
    ws_tx = wb.active
    assert ws_tx is not None
    ws_tx.title = "Transacciones"
    ws_diario = wb.create_sheet("Desglose Diario")
    ws_res = wb.create_sheet("Resumen de Cortes y Pagos")

    legacy_tx_headers = [
        "Fecha",
        "Estado",
        "Tipo",
        "Detalles",
        "Puntos",
        "Retiro (USD)",
        "Categoría",
        "¿Cuenta para Trabajador?",
        "Puntos Base Trabajador",
        "Comisión 50% (USD)",
        "Corte",
        "Pago de Corte (USD)",
    ]
    ws_tx.append(legacy_tx_headers)

    c1 = "Corte 1 (Pagado)"
    c2 = "Corte 2 (Pendiente)"
    surv_det = "Survey Completion - Survey for you!"

    raw_rows: list[tuple[date, str, str, str, int | None, Decimal | None, str, Decimal | None]] = [
        # --- Corte 1 (Pagado): Worker = 4790 pts, Bonus = 123, Sin crédito = 69, Retiros = 20 ---
        (date(2026, 11, 2), "Approved", "Gift", "Survey not a match", 2, None, c1, None),
        (date(2026, 11, 3), "Approved", "Survey", surv_det, 4400, None, c1, None),
        (
            date(2026, 11, 8),
            "Approved",
            "Elite Badge Bonus",
            "Elite Badge Bonus",
            120,
            None,
            c1,
            None,
        ),
        (
            date(2026, 11, 16),
            "Rejected (Sin crédito)",
            "Survey",
            "Survey Completion - Survey for you! - Taken On Nov 3",
            69,
            None,
            c1,
            None,
        ),
        (
            date(2026, 11, 20),
            "Approved",
            "Withdrawal",
            "Money Redeemed via Google Play gift code gift card",
            None,
            Decimal("5.00"),
            c1,
            None,
        ),
        (
            date(2026, 11, 22),
            "Approved",
            "Leaderboard",
            "Leaderboard Weekly Winner (November 16th, 2026 - November 22nd, 2026)",
            3,
            None,
            c1,
            None,
        ),
        (
            date(2026, 11, 25),
            "Approved",
            "Withdrawal",
            "Money Redeemed via Google Play gift code gift card",
            None,
            Decimal("15.00"),
            c1,
            None,
        ),
        (date(2026, 11, 26), "Approved", "Survey", surv_det, 68, None, c1, None),
        (date(2026, 11, 28), "Approved", "Survey", surv_det, 145, None, c1, None),
        (date(2026, 11, 28), "Approved", "Survey", surv_det, 175, None, c1, Decimal("26.00")),
        # --- Corte 2 (Pendiente): Worker = 4830 pts, Bonus = 662, Retiros = 68.73 ---
        (
            date(2026, 11, 28),
            "Approved",
            "Profile Survey",
            "Survey Completion - Profile Survey",
            5,
            None,
            c2,
            None,
        ),
        (
            date(2026, 11, 28),
            "Approved",
            "Quick Question",
            "Quick Question Completion",
            2,
            None,
            c2,
            None,
        ),
        (
            date(2026, 11, 28),
            "Approved",
            "Poll",
            "Poll Completion - Do you like trying new restaurants?",
            5,
            None,
            c2,
            None,
        ),
        (
            date(2026, 11, 29),
            "Approved",
            "Withdrawal",
            "Money Redeemed via Amazon.com gift card",
            None,
            Decimal("32.73"),
            c2,
            None,
        ),
        (
            date(2026, 11, 29),
            "Approved",
            "Leaderboard",
            "Leaderboard Weekly Winner (November 23rd, 2026 - November 29th, 2026)",
            3,
            None,
            c2,
            None,
        ),
        (
            date(2026, 11, 29),
            "Approved",
            "Elite Survey Bonus",
            "Gold Badge - Weekly",
            659,
            None,
            c2,
            None,
        ),
        (
            date(2026, 11, 30),
            "Rejected (Reversión)",
            "Survey",
            "Survey Completion - Survey for you! - Taken On Nov 26",
            68,
            None,
            c2,
            None,
        ),
        (
            date(2026, 12, 2),
            "Approved",
            "Withdrawal",
            "Money Redeemed via Amazon.com gift card",
            None,
            Decimal("36.00"),
            c2,
            None,
        ),
        (date(2026, 12, 3), "Approved", "Survey", surv_det, 4765, None, c2, None),
        (
            date(2026, 12, 4),
            "Approved",
            "Profile Survey",
            "Survey Completion - Profile Survey",
            5,
            None,
            c2,
            None,
        ),
        (
            date(2026, 12, 4),
            "Approved",
            "Poll",
            "Poll Completion - Do you like keeping your home organized?",
            5,
            None,
            c2,
            None,
        ),
        (date(2026, 12, 4), "Approved", "Survey", surv_det, 105, None, c2, None),
        # Real homogeneous tail on 2026-12-04: 3 consecutive identical Gift 2 Points!
        (date(2026, 12, 4), "Approved", "Gift", "Survey not a match", 2, None, c2, None),
        (date(2026, 12, 4), "Approved", "Gift", "Survey not a match", 2, None, c2, None),
        (date(2026, 12, 4), "Approved", "Gift", "Survey not a match", 2, None, c2, None),
    ]

    for idx, (dt, est, tip, det, pts, ret, cor, pag) in enumerate(raw_rows, start=2):
        ws_tx.cell(row=idx, column=1, value=dt).number_format = "yyyy-mm-dd"
        ws_tx.cell(row=idx, column=2, value=est)
        ws_tx.cell(row=idx, column=3, value=tip)
        ws_tx.cell(row=idx, column=4, value=det)
        ws_tx.cell(row=idx, column=5, value=pts)
        ws_tx.cell(row=idx, column=6, value=ret)
        ws_tx.cell(
            row=idx,
            column=7,
            value=(
                f'=IF(B{idx}="Rejected (Reversión)","Reversión (Rechazada)",'
                f'IF(B{idx}="Rejected (Sin crédito)","Rechazada (Sin crédito)",'
                f'IF(C{idx}="Withdrawal","Retiro",'
                f'IF(OR(C{idx}="Elite Badge Bonus",C{idx}="Elite Survey Bonus",C{idx}="Leaderboard"),'  # noqa: E501
                f'"Bono Semanal/Ranking",'
                f'IF(C{idx}="Survey","Encuesta",'
                f'IF(OR(C{idx}="Gift",C{idx}="Survey OQ"),"No calificada",'
                f'IF(OR(C{idx}="Profile Survey",C{idx}="Poll",C{idx}="Quick Question"),'
                f'"Perfil / Poll / Quick","Otro")))))))'
            ),
        )
        ws_tx.cell(
            row=idx,
            column=8,
            value=(
                f'=IF(B{idx}="Rejected (Reversión)","Reversión",'
                f'IF(OR(B{idx}<>"Approved",G{idx}="Retiro",'
                f'G{idx}="Bono Semanal/Ranking"),"No","Sí"))'
            ),
        )
        ws_tx.cell(
            row=idx,
            column=9,
            value=f'=IF(H{idx}="Sí",E{idx},IF(H{idx}="Reversión",-E{idx},0))',
        )
        ws_tx.cell(row=idx, column=10, value=f"=(I{idx}/100)*0.5")
        ws_tx.cell(row=idx, column=11, value=cor)
        ws_tx.cell(row=idx, column=12, value=pag)

    # Simulate Google Sheets 1000-row blank padding
    ws_tx.cell(row=1000, column=1, value=None)

    ws_diario.append(
        [
            "Fecha",
            "Corte",
            "Cant. Encuestas",
            "Pts Encuestas",
            "Cant. No Calif.",
            "Pts No Calificadas",
            "Pts Perfil / Polls / Quick",
            "Reversiones (Pts)",
            "Total Base Trabajador (Pts)",
            "Comisión 50% del Día (USD)",
            "Bonos Semanales y Ranking (Pts)",
            "Rechazadas Sin Crédito (Pts)",
            "Total Aprobado del Día (Pts)",
            "Retiros del Día (USD)",
        ]
    )

    # Legacy 15-column Resumen de Cortes y Pagos (no Tasa Comisión!)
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
            "Comisión 50% Calculada (USD)",
            "Pago Real de Corte (USD)",
            "Bono Motivacional / Extra Otorgado (USD)",
            "Saldo Pendiente Trabajador (USD)",
            "Retiros Realizados (USD)",
            "Ganancia Neta Propia (USD)",
        ]
    )
    for r, cname in ((2, c1), (3, c2)):
        ws_res.cell(row=r, column=1, value=cname)
        ws_res.cell(row=r, column=2, value=f"=COUNTIF(Transacciones!$K$2:$K$2000,A{r})")
        ws_res.cell(
            row=r,
            column=10,
            value=f"=SUMIFS(Transacciones!$J$2:$J$2000,Transacciones!$K$2:$K$2000,A{r})",
        )
    ws_res.cell(row=4, column=1, value="Acumulado Total")
    ws_res.cell(row=4, column=2, value="=SUM(B2:B3)")

    wb.save(xlsx_path)
    wb.close()
    return xlsx_path
