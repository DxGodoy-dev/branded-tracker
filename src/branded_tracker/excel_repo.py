"""Excel (.xlsx) persistence, backups, acyclic Google Sheets formulas, and auditing."""

from __future__ import annotations

import contextlib
import os
import re
import shutil
from collections.abc import Sequence
from dataclasses import replace
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from branded_tracker.models import (
    AuditReport,
    Category,
    CutRateInfo,
    StoredTransaction,
    SyncCopyResult,
    TransactionStatus,
    parse_decimal_strict,
)
from branded_tracker.rules import (
    build_daily_breakdowns,
    classify_transaction,
    compute_conciliation,
    compute_disqualification_metrics,
    format_cut_label,
    parse_cut_label,
    resolve_cut_dates,
    resolve_cut_rate,
    summarize_cuts,
)

SHEET_TRANSACCIONES = "Transacciones"
SHEET_DIARIO = "Desglose Diario"
SHEET_RESUMEN = "Resumen de Cortes y Pagos"
REQUIRED_SHEETS: tuple[str, ...] = (SHEET_TRANSACCIONES, SHEET_DIARIO, SHEET_RESUMEN)

TX_HEADERS: tuple[str, ...] = (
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
)

DIARIO_HEADERS: tuple[str, ...] = (
    "Fecha",
    "Corte",
    "Cant. Encuestas",
    "Pts Encuestas",
    "Cant. No Calif.",
    "Pts No Calificadas",
    "Pts Perfil / Polls / Quick",
    "Reversiones (Pts)",
    "Total Base Trabajador (Pts)",
    "Comisión del Día (USD)",
    "Bonos Semanales y Ranking (Pts)",
    "Rechazadas Sin Crédito (Pts)",
    "Total Aprobado del Día (Pts)",
    "Retiros del Día (USD)",
)

RESUMEN_HEADERS: tuple[str, ...] = (
    "Corte",
    "Fecha Inicio",
    "Fecha Cierre",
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
)

_EXCEL_ERROR_TOKENS: tuple[str, ...] = (
    "#REF!",
    "#NAME?",
    "#VALUE!",
    "#N/A",
    "#DIV/0!",
    "#ERROR!",
    "#NUM!",
)

_INDEX_RANGE_RE = re.compile(r"'Resumen de Cortes y Pagos'!\$[AL]\$2:\$[AL]\$(\d+)")

_HEADER_FILL = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
_HEADER_FONT = Font(bold=True, color="FFFFFF")
_TOTAL_FILL = PatternFill(fill_type="solid", start_color="D9E1F2", end_color="D9E1F2")
_TOTAL_FONT = Font(bold=True, color="000000")
_CONCIL_HEADER_FILL = PatternFill(fill_type="solid", start_color="2F5597", end_color="2F5597")
_THIN_SIDE = Side(border_style="thin", color="D9D9D9")
_CELL_BORDER = Border(
    left=_THIN_SIDE,
    right=_THIN_SIDE,
    top=_THIN_SIDE,
    bottom=_THIN_SIDE,
)


def _cell_to_decimal(val: object) -> Decimal | None:
    """Convert an openpyxl numeric/string cell value into Decimal without keeping float."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, Decimal):
        return val
    if isinstance(val, int):
        return Decimal(val)
    if isinstance(val, float):
        return Decimal(str(val))
    if isinstance(val, str):
        stripped = val.strip()
        if not stripped or stripped.startswith("="):
            return None
        return parse_decimal_strict(stripped)
    return None


def _cell_to_int(val: object) -> int | None:
    """Convert an openpyxl numeric cell value into int."""
    dec = _cell_to_decimal(val)
    if dec is None:
        return None
    return int(dec)


def _cell_to_date(val: object, row_idx: int, sheet_label: str = SHEET_TRANSACCIONES) -> date:
    """Convert an openpyxl date/datetime/serial/ISO cell value into datetime.date."""
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        converted = from_excel(val)
        if isinstance(converted, datetime):
            return converted.date()
    if isinstance(val, str):
        cleaned = val.strip()[:10]
        return date.fromisoformat(cleaned)
    msg = f"Fecha inválida en {sheet_label} fila {row_idx}: {val!r}"
    raise ValueError(msg)


def _cell_to_optional_date(
    val: object,
    row_idx: int,
    sheet_label: str = SHEET_RESUMEN,
) -> date | None:
    """Convert a Resumen date cell into datetime.date, treating 'En curso'/blank as None."""
    if val is None:
        return None
    if isinstance(val, str):
        stripped = val.strip()
        lowered = stripped.lower()
        if (
            not stripped
            or lowered == "en curso"
            or stripped in ("—", "-")
            or stripped.startswith("=")
        ):
            return None
    return _cell_to_date(val, row_idx, sheet_label=sheet_label)


def _parse_stored_status(raw: object, row_idx: int) -> TransactionStatus:
    text = str(raw or "").strip()
    for member in TransactionStatus:
        if text == member.value:
            return member
    lowered = text.lower()
    if lowered == "approved":
        return TransactionStatus.APPROVED
    if "reversi" in lowered:
        return TransactionStatus.REJECTED_REVERSAL
    if "sin cr" in lowered:
        return TransactionStatus.REJECTED_NO_CREDIT
    if lowered.startswith("rejected"):
        return TransactionStatus.REJECTED_NO_CREDIT
    msg = f"Estado inválido en Transacciones fila {row_idx}: {raw!r}"
    raise ValueError(msg)


def _is_tx_row_empty(row_values: Sequence[object]) -> bool:
    """Detect blank Google-Sheets-padded rows by checking literal columns A..F."""
    return all(val is None or (isinstance(val, str) and not val.strip()) for val in row_values[:6])


def build_transacciones_formulas(row_idx: int, last_cut_row: int) -> tuple[str, str, str, str]:
    """Return Google-Sheets-compatible formulas (G, H, I, J) for row_idx.

    last_cut_row is strictly t - 1 (excluding the Acumulado Total row t).
    """
    r = row_idx
    c_last = max(2, last_cut_row)
    col_g = (
        f'=IF(B{r}="Rejected (Reversión)","Reversión (Rechazada)",'
        f'IF(B{r}="Rejected (Sin crédito)","Rechazada (Sin crédito)",'
        f'IF(C{r}="Withdrawal","Retiro",'
        f'IF(OR(C{r}="Elite Badge Bonus",C{r}="Elite Survey Bonus",C{r}="Leaderboard"),'
        f'"Bono Semanal/Ranking",'
        f'IF(C{r}="Survey","Encuesta",'
        f'IF(OR(C{r}="Gift",C{r}="Survey OQ"),"No calificada",'
        f'IF(OR(C{r}="Profile Survey",C{r}="Poll",C{r}="Quick Question"),'
        f'"Perfil / Poll / Quick","Otro")))))))'
    )
    col_h = (
        f'=IF(B{r}="Rejected (Reversión)","Reversión",'
        f'IF(OR(B{r}<>"Approved",G{r}="Retiro",G{r}="Bono Semanal/Ranking"),"No","Sí"))'
    )
    col_i = f'=IF(H{r}="Sí",E{r},IF(H{r}="Reversión",-E{r},0))'
    col_j = (
        f"=IFERROR((I{r}/100)*INDEX('{SHEET_RESUMEN}'!$L$2:$L${c_last},"
        f"MATCH(K{r},'{SHEET_RESUMEN}'!$A$2:$A${c_last},0)),0)"
    )
    return col_g, col_h, col_i, col_j


def _read_cut_rates_from_resumen(
    ws_resumen: Worksheet,
    default_new_rate: Decimal,
) -> list[CutRateInfo]:
    """Read CutRateInfo list from Resumen de Cortes y Pagos (primary source of truth)."""
    header_row = [
        str(ws_resumen.cell(row=1, column=col).value or "").strip()
        for col in range(1, ws_resumen.max_column + 1)
    ]
    rate_col_idx: int | None = None
    start_col_idx: int | None = None
    close_col_idx: int | None = None
    for idx, title in enumerate(header_row, start=1):
        if title == "Tasa Comisión":
            rate_col_idx = idx
        elif title == "Fecha Inicio":
            start_col_idx = idx
        elif title == "Fecha Cierre":
            close_col_idx = idx

    cuts: list[CutRateInfo] = []
    for r in range(2, ws_resumen.max_row + 1):
        raw_corte = ws_resumen.cell(row=r, column=1).value
        if raw_corte is None:
            break
        corte_str = str(raw_corte).strip()
        if not corte_str or corte_str.lower() == "acumulado total":
            break
        try:
            num, pagado = parse_cut_label(corte_str)
        except ValueError:
            break

        existing_rate: Decimal | None = None
        if rate_col_idx is not None:
            raw_rate = ws_resumen.cell(row=r, column=rate_col_idx).value
            existing_rate = _cell_to_decimal(raw_rate)

        fecha_inicio: date | None = None
        if start_col_idx is not None:
            try:
                fecha_inicio = _cell_to_optional_date(
                    ws_resumen.cell(row=r, column=start_col_idx).value,
                    r,
                    SHEET_RESUMEN,
                )
            except ValueError:
                fecha_inicio = None

        fecha_cierre: date | None = None
        if close_col_idx is not None and pagado:
            try:
                fecha_cierre = _cell_to_optional_date(
                    ws_resumen.cell(row=r, column=close_col_idx).value,
                    r,
                    SHEET_RESUMEN,
                )
            except ValueError:
                fecha_cierre = None

        resolved_rate = resolve_cut_rate(num, existing_rate, default_new_rate)
        cuts.append(
            CutRateInfo(
                corte=format_cut_label(num, pagado),
                numero=num,
                pagado=pagado,
                tasa=resolved_rate,
                fecha_inicio=fecha_inicio,
                fecha_cierre=fecha_cierre,
            )
        )

    return cuts


def load_workbook_state(
    xlsx_path: Path,
    default_new_rate: Decimal,
) -> tuple[list[StoredTransaction], list[CutRateInfo]]:
    """Load transactions and cut rate metadata (preserving 0-row pending cuts)."""
    if not xlsx_path.exists():
        initial_rate = resolve_cut_rate(1, None, default_new_rate)
        initial_cut = CutRateInfo(
            corte="Corte 1 (Pendiente)",
            numero=1,
            pagado=False,
            tasa=initial_rate,
        )
        return [], [initial_cut]

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    try:
        if SHEET_TRANSACCIONES not in wb.sheetnames:
            msg = f"El archivo {xlsx_path} no contiene la pestaña {SHEET_TRANSACCIONES!r}."
            raise ValueError(msg)

        ws_tx = wb[SHEET_TRANSACCIONES]
        transactions: list[StoredTransaction] = []

        for r in range(2, ws_tx.max_row + 1):
            row_vals = [ws_tx.cell(row=r, column=c).value for c in range(1, 13)]
            if _is_tx_row_empty(row_vals):
                continue

            tx_date = _cell_to_date(row_vals[0], r)
            estado = _parse_stored_status(row_vals[1], r)
            tipo = str(row_vals[2] or "").strip()
            detalles = " ".join(str(row_vals[3] or "").split())
            puntos = _cell_to_int(row_vals[4])
            retiro_usd = _cell_to_decimal(row_vals[5])
            corte = " ".join(str(row_vals[10] or "").split())
            pago_corte_usd = _cell_to_decimal(row_vals[11])

            transactions.append(
                StoredTransaction(
                    row_number=len(transactions) + 2,
                    fecha=tx_date,
                    estado=estado,
                    tipo=tipo,
                    detalles=detalles,
                    puntos=puntos,
                    retiro_usd=retiro_usd,
                    corte=corte,
                    pago_corte_usd=pago_corte_usd,
                )
            )

        cuts: list[CutRateInfo] = []
        if SHEET_RESUMEN in wb.sheetnames:
            cuts = _read_cut_rates_from_resumen(wb[SHEET_RESUMEN], default_new_rate)

        known_corte_names = {c.corte for c in cuts}
        for tx in transactions:
            if tx.corte and tx.corte not in known_corte_names:
                num, pagado = parse_cut_label(tx.corte)
                cuts.append(
                    CutRateInfo(
                        corte=format_cut_label(num, pagado),
                        numero=num,
                        pagado=pagado,
                        tasa=resolve_cut_rate(num, None, default_new_rate),
                    )
                )
                known_corte_names.add(tx.corte)

        cuts.sort(key=lambda c: c.numero)

        if not cuts:
            initial_rate = resolve_cut_rate(1, None, default_new_rate)
            cuts = [
                CutRateInfo(
                    corte="Corte 1 (Pendiente)",
                    numero=1,
                    pagado=False,
                    tasa=initial_rate,
                )
            ]

        return transactions, resolve_cut_dates(cuts, transactions)
    finally:
        wb.close()


def _create_backup(xlsx_path: Path, backup_dir: Path) -> Path | None:
    """Create a timestamped byte-for-byte backup in backup_dir if xlsx_path exists."""
    if not xlsx_path.exists():
        return None
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup_path = backup_dir / f"{xlsx_path.stem}_{stamp}{xlsx_path.suffix}"
    shutil.copy2(xlsx_path, backup_path)
    return backup_path


def _style_header_row(ws: Worksheet, headers: Sequence[str]) -> None:
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=text)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _CELL_BORDER
    ws.row_dimensions[1].height = 28


def _populate_transacciones_sheet(
    ws: Worksheet,
    transactions: Sequence[StoredTransaction],
    last_cut_row: int,
) -> None:
    _style_header_row(ws, TX_HEADERS)

    for idx, tx in enumerate(transactions, start=2):
        c_date = ws.cell(row=idx, column=1, value=tx.fecha)
        c_date.number_format = "yyyy-mm-dd"

        ws.cell(row=idx, column=2, value=tx.estado.value)
        ws.cell(row=idx, column=3, value=tx.tipo)
        ws.cell(row=idx, column=4, value=tx.detalles)

        c_pts = ws.cell(row=idx, column=5, value=tx.puntos)
        c_pts.number_format = "#,##0"

        c_ret = ws.cell(row=idx, column=6, value=tx.retiro_usd)
        c_ret.number_format = "#,##0.00"

        f_g, f_h, f_i, f_j = build_transacciones_formulas(idx, last_cut_row)
        ws.cell(row=idx, column=7, value=f_g)
        ws.cell(row=idx, column=8, value=f_h)

        c_base = ws.cell(row=idx, column=9, value=f_i)
        c_base.number_format = "#,##0"

        c_com = ws.cell(row=idx, column=10, value=f_j)
        c_com.number_format = "0.000"

        ws.cell(row=idx, column=11, value=tx.corte)

        c_pago = ws.cell(row=idx, column=12, value=tx.pago_corte_usd)
        c_pago.number_format = "#,##0.00"

        for col_i in range(1, 13):
            ws.cell(row=idx, column=col_i).border = _CELL_BORDER

    ws.freeze_panes = "A2"
    end_filter_row = max(2, len(transactions) + 1)
    ws.auto_filter.ref = f"$A$1:$L${end_filter_row}"

    widths = (12, 22, 20, 48, 10, 14, 24, 22, 20, 16, 20, 18)
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _populate_diario_sheet(
    ws: Worksheet,
    transactions: Sequence[StoredTransaction],
    cut_rates: Sequence[CutRateInfo],
    r_max: int,
) -> None:
    _style_header_row(ws, DIARIO_HEADERS)
    daily_rows = build_daily_breakdowns(transactions, cut_rates)

    for offset, day in enumerate(daily_rows):
        r = offset + 2
        c_date = ws.cell(row=r, column=1, value=day.fecha)
        c_date.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=2, value=day.corte)

        t_sh = SHEET_TRANSACCIONES
        a_rng = f"{t_sh}!$A$2:$A${r_max}"
        b_rng = f"{t_sh}!$B$2:$B${r_max}"
        e_rng = f"{t_sh}!$E$2:$E${r_max}"
        f_rng = f"{t_sh}!$F$2:$F${r_max}"
        g_rng = f"{t_sh}!$G$2:$G${r_max}"
        h_rng = f"{t_sh}!$H$2:$H${r_max}"
        i_rng = f"{t_sh}!$I$2:$I${r_max}"
        j_rng = f"{t_sh}!$J$2:$J${r_max}"
        k_rng = f"{t_sh}!$K$2:$K${r_max}"

        formulas: tuple[tuple[str, str], ...] = (
            (f'=COUNTIFS({a_rng},A{r},{k_rng},B{r},{g_rng},"Encuesta")', "#,##0"),
            (f'=SUMIFS({e_rng},{a_rng},A{r},{k_rng},B{r},{g_rng},"Encuesta")', "#,##0"),
            (f'=COUNTIFS({a_rng},A{r},{k_rng},B{r},{g_rng},"No calificada")', "#,##0"),
            (f'=SUMIFS({e_rng},{a_rng},A{r},{k_rng},B{r},{g_rng},"No calificada")', "#,##0"),
            (
                f'=SUMIFS({e_rng},{a_rng},A{r},{k_rng},B{r},{g_rng},"Perfil / Poll / Quick")',
                "#,##0",
            ),
            (f'=SUMIFS({i_rng},{a_rng},A{r},{k_rng},B{r},{h_rng},"Reversión")', "#,##0"),
            (f"=SUMIFS({i_rng},{a_rng},A{r},{k_rng},B{r})", "#,##0"),
            (f"=SUMIFS({j_rng},{a_rng},A{r},{k_rng},B{r})", "0.000"),
            (f'=SUMIFS({e_rng},{a_rng},A{r},{k_rng},B{r},{g_rng},"Bono Semanal/Ranking")', "#,##0"),
            (
                f'=SUMIFS({e_rng},{a_rng},A{r},{k_rng},B{r},{g_rng},"Rechazada (Sin crédito)")',
                "#,##0",
            ),
            (f'=SUMIFS({e_rng},{a_rng},A{r},{k_rng},B{r},{b_rng},"Approved")', "#,##0"),
            (f"=SUMIFS({f_rng},{a_rng},A{r},{k_rng},B{r})", "#,##0.00"),
        )

        for col_offset, (formula, num_fmt) in enumerate(formulas, start=3):
            cell = ws.cell(row=r, column=col_offset, value=formula)
            cell.number_format = num_fmt

        for col_i in range(1, 15):
            ws.cell(row=r, column=col_i).border = _CELL_BORDER

    total_row = len(daily_rows) + 2
    ws.cell(row=total_row, column=1, value="TOTAL GENERAL")
    ws.cell(row=total_row, column=2, value="Todos los cortes")

    total_formats = (
        "#,##0",
        "#,##0",
        "#,##0",
        "#,##0",
        "#,##0",
        "#,##0",
        "#,##0",
        "0.000",
        "#,##0",
        "#,##0",
        "#,##0",
        "#,##0.00",
    )
    for col_idx, num_fmt in enumerate(total_formats, start=3):
        col_let = get_column_letter(col_idx)
        sum_formula = f"=SUM({col_let}2:{col_let}{total_row - 1})" if daily_rows else "=0"
        cell = ws.cell(row=total_row, column=col_idx, value=sum_formula)
        cell.number_format = num_fmt

    for col_i in range(1, 15):
        t_cell = ws.cell(row=total_row, column=col_i)
        t_cell.fill = _TOTAL_FILL
        t_cell.font = _TOTAL_FONT
        t_cell.border = _CELL_BORDER

    ws.freeze_panes = "C2"
    filter_end = max(2, total_row - 1)
    ws.auto_filter.ref = f"$A$1:$N${filter_end}"

    widths = (12, 20, 15, 14, 15, 16, 20, 16, 22, 20, 24, 24, 22, 18)
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _populate_resumen_sheet(
    ws: Worksheet,
    cut_rates: Sequence[CutRateInfo],
    r_max: int,
) -> None:
    _style_header_row(ws, RESUMEN_HEADERS)

    t_sh = SHEET_TRANSACCIONES
    b_rng = f"{t_sh}!$B$2:$B${r_max}"
    e_rng = f"{t_sh}!$E$2:$E${r_max}"
    f_rng = f"{t_sh}!$F$2:$F${r_max}"
    g_rng = f"{t_sh}!$G$2:$G${r_max}"
    h_rng = f"{t_sh}!$H$2:$H${r_max}"
    i_rng = f"{t_sh}!$I$2:$I${r_max}"
    k_rng = f"{t_sh}!$K$2:$K${r_max}"
    l_rng = f"{t_sh}!$L$2:$L${r_max}"

    for idx, cut in enumerate(cut_rates, start=2):
        ws.cell(row=idx, column=1, value=cut.corte)

        c_start = ws.cell(row=idx, column=2, value=cut.fecha_inicio)
        if cut.fecha_inicio is not None:
            c_start.number_format = "yyyy-mm-dd"
        c_start.alignment = Alignment(horizontal="center")

        if cut.pagado and cut.fecha_cierre is not None:
            c_end = ws.cell(row=idx, column=3, value=cut.fecha_cierre)
            c_end.number_format = "yyyy-mm-dd"
        else:
            c_end = ws.cell(row=idx, column=3, value="En curso")
        c_end.alignment = Alignment(horizontal="center")

        c_reg = ws.cell(row=idx, column=4, value=f"=COUNTIF({k_rng},A{idx})")
        c_reg.number_format = "#,##0"

        c_brut = ws.cell(
            row=idx,
            column=5,
            value=f'=SUMIFS({e_rng},{k_rng},A{idx},{b_rng},"Approved")',
        )
        c_brut.number_format = "#,##0"

        c_rev = ws.cell(
            row=idx,
            column=6,
            value=f'=SUMIFS({i_rng},{k_rng},A{idx},{h_rng},"Reversión")',
        )
        c_rev.number_format = "#,##0"

        c_pnet = ws.cell(row=idx, column=7, value=f"=E{idx}+F{idx}")
        c_pnet.number_format = "#,##0"

        c_pusd = ws.cell(row=idx, column=8, value=f"=G{idx}/100")
        c_pusd.number_format = "#,##0.00"

        c_bon = ws.cell(
            row=idx,
            column=9,
            value=f'=SUMIFS({e_rng},{k_rng},A{idx},{g_rng},"Bono Semanal/Ranking")',
        )
        c_bon.number_format = "#,##0"

        c_rsc = ws.cell(
            row=idx,
            column=10,
            value=f'=SUMIFS({e_rng},{k_rng},A{idx},{g_rng},"Rechazada (Sin crédito)")',
        )
        c_rsc.number_format = "#,##0"

        c_base = ws.cell(row=idx, column=11, value=f"=SUMIFS({i_rng},{k_rng},A{idx})")
        c_base.number_format = "#,##0"

        # Column L (12): literal Tasa Comisión (0.50 for Cortes 1 & 2, 0.55 for >= 3)
        c_rate = ws.cell(row=idx, column=12, value=cut.tasa)
        c_rate.number_format = "0%"

        # Column M (13): Decoupled from Transacciones!J to prevent circular dependency!
        c_com = ws.cell(row=idx, column=13, value=f"=(K{idx}/100)*L{idx}")
        c_com.number_format = "#,##0.00"

        c_pago = ws.cell(row=idx, column=14, value=f"=SUMIFS({l_rng},{k_rng},A{idx})")
        c_pago.number_format = "#,##0.00"

        c_motiv = ws.cell(row=idx, column=15, value=f"=IF(N{idx}>0,N{idx}-M{idx},0)")
        c_motiv.number_format = "#,##0.00"

        c_pend = ws.cell(row=idx, column=16, value=f"=IF(N{idx}>0,0,M{idx})")
        c_pend.number_format = "#,##0.00"

        c_ret = ws.cell(row=idx, column=17, value=f"=SUMIFS({f_rng},{k_rng},A{idx})")
        c_ret.number_format = "#,##0.00"

        c_gan = ws.cell(row=idx, column=18, value=f"=H{idx}-IF(N{idx}>0,N{idx},M{idx})")
        c_gan.number_format = "#,##0.00"

        for col_i in range(1, 19):
            ws.cell(row=idx, column=col_i).border = _CELL_BORDER

    # Row t: Acumulado Total
    t = len(cut_rates) + 2
    last_c = t - 1
    ws.cell(row=t, column=1, value="Acumulado Total")
    c_tot_start = ws.cell(row=t, column=2, value="—")
    c_tot_start.alignment = Alignment(horizontal="center")
    c_tot_end = ws.cell(row=t, column=3, value="—")
    c_tot_end.alignment = Alignment(horizontal="center")

    sum_cols_formats: dict[int, str] = {
        4: "#,##0",
        5: "#,##0",
        6: "#,##0",
        7: "#,##0",
        8: "#,##0.00",
        9: "#,##0",
        10: "#,##0",
        11: "#,##0",
        13: "#,##0.00",
        14: "#,##0.00",
        15: "#,##0.00",
        16: "#,##0.00",
        17: "#,##0.00",
        18: "#,##0.00",
    }
    for col_idx, num_fmt in sum_cols_formats.items():
        col_let = get_column_letter(col_idx)
        cell = ws.cell(row=t, column=col_idx, value=f"=SUM({col_let}2:{col_let}{last_c})")
        cell.number_format = num_fmt

    c_eff_rate = ws.cell(row=t, column=12, value=f"=IF(K{t}>0,M{t}/(K{t}/100),0)")
    c_eff_rate.number_format = "0.0%"

    for col_i in range(1, 19):
        tot_cell = ws.cell(row=t, column=col_i)
        tot_cell.fill = _TOTAL_FILL
        tot_cell.font = _TOTAL_FONT
        tot_cell.border = _CELL_BORDER

    # Platform Balance Conciliation Block starting at c0 = t + 3
    c0 = t + 3
    ws.cell(row=c0, column=1, value="Conciliación de Saldo en Plataforma (Branded Surveys)")
    ws.cell(row=c0, column=4, value="Valor")
    ws.cell(row=c0, column=5, value="Nota / Control")
    ws.merge_cells(start_row=c0, start_column=1, end_row=c0, end_column=3)
    ws.merge_cells(start_row=c0, start_column=5, end_row=c0, end_column=9)
    for col_i in range(1, 10):
        h_cell = ws.cell(row=c0, column=col_i)
        h_cell.fill = _CONCIL_HEADER_FILL
        h_cell.font = _HEADER_FONT
        h_cell.border = _CELL_BORDER

    concil_rows: tuple[tuple[str, str, str, str], ...] = (
        (
            "Producción Neta Acumulada (Pts)",
            f"=G{t}",
            "#,##0",
            "Aprobados brutos menos reversiones",
        ),
        (
            "Retiros Realizados (en Pts)",
            f"=-Q{t}*100",
            "#,##0",
            "Equivalente en puntos (100 pts = $1.00)",
        ),
        (
            "Saldo Teórico Restante en Cuenta (Pts)",
            f"=D{c0 + 1}+D{c0 + 2}",
            "#,##0",
            "Debe cuadrar con tu saldo visible en Branded Surveys",
        ),
        (
            "Equivalente Saldo Restante (USD)",
            f"=D{c0 + 3}/100",
            "#,##0.00",
            "Valor en dólares del saldo pendiente por retirar",
        ),
        (
            "Total Bonos Motivacionales / Extra Otorgados (USD)",
            f"=O{t}",
            "#,##0.00",
            "Control informativo — NO se descuenta al trabajador",
        ),
    )

    for offset, (label, formula, num_fmt, note) in enumerate(concil_rows, start=1):
        row_num = c0 + offset
        ws.cell(row=row_num, column=1, value=label)
        val_cell = ws.cell(row=row_num, column=4, value=formula)
        val_cell.number_format = num_fmt
        ws.cell(row=row_num, column=5, value=note)
        ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=3)
        ws.merge_cells(start_row=row_num, start_column=5, end_row=row_num, end_column=9)
        is_highlight = offset in (3, 4)
        for col_i in range(1, 10):
            b_cell = ws.cell(row=row_num, column=col_i)
            b_cell.border = _CELL_BORDER
            if is_highlight:
                b_cell.fill = _TOTAL_FILL
                b_cell.font = _TOTAL_FONT

    ws.freeze_panes = "D2"
    widths = (22, 14, 14, 12, 18, 16, 18, 18, 22, 22, 20, 15, 20, 20, 24, 22, 20, 20)
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _save_workbook_atomically(
    xlsx_path: Path,
    backup_dir: Path,
    transactions: Sequence[StoredTransaction],
    cut_rates: Sequence[CutRateInfo],
) -> Path | None:
    """Backup existing workbook and atomically write the 3-sheet Google-Sheets workbook."""
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    backup_path = _create_backup(xlsx_path, backup_dir)

    wb = Workbook()
    default_sheet = wb.active
    if default_sheet is not None:
        default_sheet.title = SHEET_TRANSACCIONES
        ws_tx = default_sheet
    else:
        ws_tx = wb.create_sheet(title=SHEET_TRANSACCIONES)

    ws_diario = wb.create_sheet(title=SHEET_DIARIO)
    ws_resumen = wb.create_sheet(title=SHEET_RESUMEN)

    ordered_cuts = sorted(cut_rates, key=lambda c: c.numero)
    last_cut_row = len(ordered_cuts) + 1  # Strictly t - 1!
    r_max = max(10000, len(transactions) + 2000)

    _populate_transacciones_sheet(ws_tx, transactions, last_cut_row)
    _populate_diario_sheet(ws_diario, transactions, ordered_cuts, r_max)
    _populate_resumen_sheet(ws_resumen, ordered_cuts, r_max)

    tmp_path = xlsx_path.parent / f".{xlsx_path.name}.{os.getpid()}.tmp"
    try:
        wb.save(tmp_path)
        wb.close()
        os.replace(tmp_path, xlsx_path)
    except Exception:
        wb.close()
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
        raise

    return backup_path


def save_workbook_state(
    xlsx_path: Path,
    backup_dir: Path,
    transactions: Sequence[StoredTransaction],
    cut_rates: Sequence[CutRateInfo],
) -> Path | None:
    """Persist full workbook state with backup and atomic os.replace."""
    reindexed = [replace(tx, row_number=idx) for idx, tx in enumerate(transactions, start=2)]
    resolved_cuts = resolve_cut_dates(cut_rates, reindexed)
    return _save_workbook_atomically(xlsx_path, backup_dir, reindexed, resolved_cuts)


def append_transactions(
    xlsx_path: Path,
    backup_dir: Path,
    new_txs: Sequence[StoredTransaction],
    cut_rates: Sequence[CutRateInfo],
) -> Path | None:
    """Append new_txs to existing state (migrating legacy schema) and save atomically."""
    default_rate = cut_rates[-1].tasa if cut_rates else Decimal("0.55")
    existing_txs, existing_cuts = load_workbook_state(xlsx_path, default_rate)

    cuts_by_num: dict[int, CutRateInfo] = {c.numero: c for c in existing_cuts}
    for c in cut_rates:
        cuts_by_num[c.numero] = c
    merged_cuts = [cuts_by_num[k] for k in sorted(cuts_by_num)]

    combined = list(existing_txs) + list(new_txs)
    return save_workbook_state(xlsx_path, backup_dir, combined, merged_cuts)


def close_pending_cut(
    xlsx_path: Path,
    backup_dir: Path,
    target_corte: str,
    pago_real_usd: Decimal,
    next_corte_rate: Decimal,
    *,
    fecha_cierre: date | None = None,
) -> Path | None:
    """Close target_corte (requires >= 1 tx), record payment, and open Corte N+1 (Pendiente)."""
    if pago_real_usd <= Decimal("0"):
        msg = "El monto real pagado del corte debe ser mayor a $0.00 USD."
        raise ValueError(msg)

    existing_txs, existing_cuts = load_workbook_state(xlsx_path, next_corte_rate)
    target_num, is_paid = parse_cut_label(target_corte)
    if is_paid:
        msg = f"El corte {target_corte!r} ya figura como Pagado."
        raise ValueError(msg)

    matching_indices = [i for i, tx in enumerate(existing_txs) if tx.corte == target_corte]
    if not matching_indices:
        msg = (
            f"El corte {target_corte!r} tiene 0 transacciones registradas; "
            "no se puede cerrar un corte vacío."
        )
        raise ValueError(msg)

    cut_dates = [existing_txs[i].fecha for i in matching_indices]
    min_tx_date = min(cut_dates)
    max_tx_date = max(cut_dates)
    resolved_close = fecha_cierre if fecha_cierre is not None else max_tx_date

    target_cut = next((c for c in existing_cuts if c.numero == target_num), None)
    closed_start = (
        target_cut.fecha_inicio
        if target_cut is not None and target_cut.fecha_inicio is not None
        else min_tx_date
    )
    if resolved_close < closed_start:
        msg = (
            f"La fecha de cierre ({resolved_close.isoformat()}) no puede ser anterior "
            f"a la fecha de inicio del corte ({closed_start.isoformat()})."
        )
        raise ValueError(msg)
    if resolved_close < max_tx_date:
        msg = (
            f"La fecha de cierre ({resolved_close.isoformat()}) no puede ser anterior "
            f"a la última transacción del corte ({max_tx_date.isoformat()})."
        )
        raise ValueError(msg)

    paid_label = format_cut_label(target_num, True)
    last_idx = matching_indices[-1]

    updated_txs: list[StoredTransaction] = []
    for idx, tx in enumerate(existing_txs):
        if tx.corte == target_corte:
            payment = pago_real_usd if idx == last_idx else None
            updated_txs.append(replace(tx, corte=paid_label, pago_corte_usd=payment))
        else:
            updated_txs.append(tx)

    updated_cuts: list[CutRateInfo] = []
    found_cut = False
    for cut in existing_cuts:
        if cut.numero == target_num:
            updated_cuts.append(
                CutRateInfo(
                    corte=paid_label,
                    numero=cut.numero,
                    pagado=True,
                    tasa=cut.tasa,
                    fecha_inicio=closed_start,
                    fecha_cierre=resolved_close,
                )
            )
            found_cut = True
        else:
            updated_cuts.append(cut)

    if not found_cut:
        preserved_rate = resolve_cut_rate(target_num, None, next_corte_rate)
        updated_cuts.append(
            CutRateInfo(
                corte=paid_label,
                numero=target_num,
                pagado=True,
                tasa=preserved_rate,
                fecha_inicio=closed_start,
                fecha_cierre=resolved_close,
            )
        )

    next_num = max(c.numero for c in updated_cuts) + 1
    next_rate = resolve_cut_rate(next_num, None, next_corte_rate)
    updated_cuts.append(
        CutRateInfo(
            corte=format_cut_label(next_num, False),
            numero=next_num,
            pagado=False,
            tasa=next_rate,
            fecha_inicio=resolved_close,
            fecha_cierre=None,
        )
    )
    updated_cuts.sort(key=lambda c: c.numero)

    return save_workbook_state(xlsx_path, backup_dir, updated_txs, updated_cuts)


def _same_resolved_path(path_a: Path, path_b: Path) -> bool:
    """Compare two paths safely even when FUSE/9p mounts reject symlink resolution."""
    try:
        return path_a.resolve() == path_b.resolve()
    except OSError:
        return Path(os.path.abspath(path_a)) == Path(os.path.abspath(path_b))


def sync_workbook_copy(
    source_xlsx: Path,
    sync_copy_path: Path | None,
) -> SyncCopyResult | None:
    """Copy source_xlsx to sync_copy_path safely across FUSE/9p mounts without mkdir."""
    if sync_copy_path is None:
        return None
    if not source_xlsx.exists():
        return SyncCopyResult(
            synced=False,
            destination=None,
            warning=f"El archivo origen no existe: {source_xlsx}",
        )

    if sync_copy_path.exists() and sync_copy_path.is_dir():
        target_dir = sync_copy_path
        destination = sync_copy_path / source_xlsx.name
    elif sync_copy_path.suffix.lower() == ".xlsx":
        target_dir = sync_copy_path.parent
        destination = sync_copy_path
    else:
        target_dir = sync_copy_path
        destination = sync_copy_path / source_xlsx.name

    if not target_dir.exists() or not target_dir.is_dir():
        return SyncCopyResult(
            synced=False,
            destination=destination,
            warning=(
                f"El directorio destino no existe o no está montado: {target_dir}. "
                "Verifique que Google Drive esté compartido con Linux/Crostini."
            ),
        )

    if destination.exists() and destination.is_dir():
        return SyncCopyResult(
            synced=False,
            destination=destination,
            warning=f"La ruta destino apunta a un directorio en lugar de un archivo: {destination}",
        )

    if _same_resolved_path(source_xlsx, destination):
        return SyncCopyResult(
            synced=False,
            destination=destination,
            warning=(
                f"La ruta de sincronización ({destination}) coincide con el archivo origen "
                f"({source_xlsx}); copia omitida para evitar sobrescribirse a sí mismo."
            ),
        )

    tmp_dest = target_dir / f".{destination.name}.{os.getpid()}.sync.tmp"
    try:
        shutil.copyfile(source_xlsx, tmp_dest)
        os.replace(tmp_dest, destination)
        return SyncCopyResult(synced=True, destination=destination, warning=None)
    except OSError:
        with contextlib.suppress(OSError):
            tmp_dest.unlink(missing_ok=True)
        try:
            shutil.copyfile(source_xlsx, destination)
            return SyncCopyResult(synced=True, destination=destination, warning=None)
        except OSError as exc:
            return SyncCopyResult(
                synced=False,
                destination=destination,
                warning=f"No se pudo copiar el libro a {destination}: {exc}",
            )


def _contains_error_token(val: object) -> bool:
    if not isinstance(val, str):
        return False
    upper = val.upper()
    return any(tok in upper for tok in _EXCEL_ERROR_TOKENS)


def audit_workbook(
    xlsx_path: Path,
    default_new_rate: Decimal,
    platform_balance_pts: int | None = None,
) -> AuditReport:
    """Perform a non-destructive read-only structural, formula, and balance audit."""
    if not xlsx_path.exists():
        msg = f"No existe el archivo Excel a auditar: {xlsx_path}"
        raise FileNotFoundError(msg)

    formula_errors: list[str] = []
    unclassified_rows: list[int] = []
    structural_warnings: list[str] = []

    wb_formulas = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_values = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        for req_sheet in REQUIRED_SHEETS:
            if req_sheet not in wb_formulas.sheetnames:
                formula_errors.append(f"Falta pestaña obligatoria: {req_sheet!r}")

        if formula_errors:
            return AuditReport(
                schema_migrated=False,
                formula_errors=tuple(formula_errors),
                unclassified_rows=(),
                structural_warnings=tuple(structural_warnings),
                total_surveys=0,
                total_disqualified=0,
                disqualification_rate_pct=Decimal("0.00"),
                theoretical_balance_pts=0,
                platform_balance_pts=platform_balance_pts,
                balance_diff_pts=None,
            )

        ws_tx_f = wb_formulas[SHEET_TRANSACCIONES]
        ws_res_f = wb_formulas[SHEET_RESUMEN]

        resumen_headers = [
            str(ws_res_f.cell(row=1, column=c).value or "").strip()
            for c in range(1, ws_res_f.max_column + 1)
        ]
        rate_col_idx: int | None = None
        com_col_idx: int | None = None
        start_col_idx: int | None = None
        close_col_idx: int | None = None
        for idx, title in enumerate(resumen_headers, start=1):
            if title == "Tasa Comisión":
                rate_col_idx = idx
            elif title == "Comisión Calculada (USD)":
                com_col_idx = idx
            elif title == "Fecha Inicio":
                start_col_idx = idx
            elif title == "Fecha Cierre":
                close_col_idx = idx

        tx_j_header = str(ws_tx_f.cell(row=1, column=10).value or "").strip()
        has_dynamic_rates = rate_col_idx is not None and tx_j_header == "Comisión (USD)"
        has_date_cols = start_col_idx is not None and close_col_idx is not None
        schema_migrated = has_dynamic_rates and has_date_cols

        if not has_dynamic_rates:
            structural_warnings.append(
                "El libro usa aún el esquema legado (50 % fijo sin columna 'Tasa Comisión'); "
                "se migrará automáticamente en la próxima escritura."
            )
        elif not has_date_cols:
            structural_warnings.append(
                "El libro usa el esquema v0.1 (16 columnas sin 'Fecha Inicio'/'Fecha Cierre'); "
                "se migrará automáticamente a 18 columnas en la próxima escritura."
            )

        # Locate Acumulado Total row t in Resumen de Cortes y Pagos
        acumulado_row_t: int | None = None
        resumen_cut_names: set[str] = set()
        for r in range(2, ws_res_f.max_row + 1):
            raw_a = ws_res_f.cell(row=r, column=1).value
            if raw_a is None:
                continue
            label = str(raw_a).strip()
            if label.lower() == "acumulado total":
                acumulado_row_t = r
                break
            if label.startswith("Corte "):
                resumen_cut_names.add(label)

        if acumulado_row_t is None:
            formula_errors.append(f"{SHEET_RESUMEN}: No se encontró la fila 'Acumulado Total'.")

        # Scan all 3 sheets for error tokens and forbidden _xlfn. prefixes
        for sheet_name in REQUIRED_SHEETS:
            ws_f = wb_formulas[sheet_name]
            ws_v = wb_values[sheet_name]
            for r in range(1, ws_f.max_row + 1):
                for c in range(1, ws_f.max_column + 1):
                    val_f = ws_f.cell(row=r, column=c).value
                    val_v = ws_v.cell(row=r, column=c).value
                    if _contains_error_token(val_f) or _contains_error_token(val_v):
                        coord = f"{sheet_name}!{get_column_letter(c)}{r}"
                        formula_errors.append(f"Error de fórmula/valor detectado en {coord}.")
                    if (
                        isinstance(val_f, str)
                        and val_f.lstrip().startswith("=")
                        and "_xlfn." in val_f.lower()
                    ):
                        coord = f"{sheet_name}!{get_column_letter(c)}{r}"
                        formula_errors.append(
                            "Fórmula con prefijo '_xlfn.' incompatible con Google Sheets "
                            f"en {coord}."
                        )

        active_index_re = _INDEX_RANGE_RE
        if rate_col_idx is not None:
            rate_letter = get_column_letter(rate_col_idx)
            active_index_re = re.compile(
                rf"'Resumen de Cortes y Pagos'!\$[A{rate_letter}]\$2:\$[A{rate_letter}]\$(\d+)"
            )

        # Check Transacciones rows: formula presence in G..J, acyclic bounds, orphan cuts
        padded_blank_rows = 0
        tx_counts_by_corte: dict[str, int] = {}
        for r in range(2, ws_tx_f.max_row + 1):
            row_vals = [ws_tx_f.cell(row=r, column=c).value for c in range(1, 13)]
            if _is_tx_row_empty(row_vals):
                padded_blank_rows += 1
                continue

            for col_idx in (7, 8, 9, 10):
                cell_val = row_vals[col_idx - 1]
                if not isinstance(cell_val, str) or not cell_val.startswith("="):
                    coord = f"{SHEET_TRANSACCIONES}!{get_column_letter(col_idx)}{r}"
                    formula_errors.append(f"Falta fórmula esperada en {coord}.")

            if has_dynamic_rates and acumulado_row_t is not None and isinstance(row_vals[9], str):
                bounds = [int(m) for m in active_index_re.findall(row_vals[9])]
                if not bounds:
                    formula_errors.append(
                        f"{SHEET_TRANSACCIONES}!J{r}: No contiene fórmula INDEX/MATCH válida."
                    )
                elif any(b >= acumulado_row_t for b in bounds):
                    formula_errors.append(
                        f"{SHEET_TRANSACCIONES}!J{r}: Rango INDEX/MATCH alcanza fila "
                        f"{acumulado_row_t} ('Acumulado Total'), riesgo de referencia circular."
                    )

            corte_val = " ".join(str(row_vals[10] or "").split())
            tx_counts_by_corte[corte_val] = tx_counts_by_corte.get(corte_val, 0) + 1
            if corte_val not in resumen_cut_names:
                formula_errors.append(
                    f"{SHEET_TRANSACCIONES}!K{r}: Corte huérfano {corte_val!r} "
                    "no listado en Resumen."
                )

            pts_val = _cell_to_int(row_vals[4])
            if pts_val is not None and pts_val <= 0:
                structural_warnings.append(
                    f"{SHEET_TRANSACCIONES}!E{r}: Puntos debe ser entero positivo "
                    f"(encontrado {pts_val})."
                )

        if padded_blank_rows > 0:
            structural_warnings.append(
                f"Se detectaron {padded_blank_rows} filas vacías de relleno "
                "(exportación Google Sheets)."
            )

        # Check Resumen Comisión Calculada decoupling in 16-col & 18-col schemas
        if has_dynamic_rates and acumulado_row_t is not None:
            eff_com_col = com_col_idx if com_col_idx is not None else (13 if has_date_cols else 11)
            eff_com_letter = get_column_letter(eff_com_col)
            for r in range(2, acumulado_row_t):
                k_formula = ws_res_f.cell(row=r, column=eff_com_col).value
                if not isinstance(k_formula, str) or not k_formula.startswith("="):
                    formula_errors.append(
                        f"{SHEET_RESUMEN}!{eff_com_letter}{r}: Falta fórmula en Comisión Calculada."
                    )
                elif SHEET_TRANSACCIONES.lower() in k_formula.lower():
                    formula_errors.append(
                        f"{SHEET_RESUMEN}!{eff_com_letter}{r}: Referencia prohibida a "
                        f"{SHEET_TRANSACCIONES}!J (riesgo de referencia circular)."
                    )

        # Check Resumen Fecha Inicio / Fecha Cierre integrity in 18-col schema
        if (
            has_date_cols
            and start_col_idx is not None
            and close_col_idx is not None
            and acumulado_row_t is not None
        ):
            for r in range(2, acumulado_row_t):
                corte_label = " ".join(str(ws_res_f.cell(row=r, column=1).value or "").split())
                if not corte_label:
                    continue
                try:
                    num, pagado = parse_cut_label(corte_label)
                except ValueError:
                    continue

                raw_start = ws_res_f.cell(row=r, column=start_col_idx).value
                raw_close = ws_res_f.cell(row=r, column=close_col_idx).value

                if isinstance(raw_start, str) and raw_start.lstrip().startswith("="):
                    formula_errors.append(
                        f"{SHEET_RESUMEN}!B{r}: Fecha Inicio no debe usar fórmulas."
                    )
                    continue
                if isinstance(raw_close, str) and raw_close.lstrip().startswith("="):
                    formula_errors.append(
                        f"{SHEET_RESUMEN}!C{r}: Fecha Cierre no debe usar fórmulas."
                    )
                    continue

                try:
                    start_dt = _cell_to_optional_date(raw_start, r, SHEET_RESUMEN)
                except ValueError as exc:
                    formula_errors.append(f"{SHEET_RESUMEN}!B{r}: {exc}")
                    start_dt = None

                tx_count = tx_counts_by_corte.get(corte_label, 0)
                if start_dt is None and not (not pagado and num == 1 and tx_count == 0):
                    formula_errors.append(
                        f"{SHEET_RESUMEN}!B{r}: Falta Fecha Inicio válida para {corte_label!r}."
                    )

                if pagado:
                    try:
                        close_dt = _cell_to_optional_date(raw_close, r, SHEET_RESUMEN)
                    except ValueError as exc:
                        formula_errors.append(f"{SHEET_RESUMEN}!C{r}: {exc}")
                        close_dt = None
                    if close_dt is None:
                        formula_errors.append(
                            f"{SHEET_RESUMEN}!C{r}: El corte pagado {corte_label!r} "
                            "debe tener Fecha Cierre válida."
                        )
                    elif start_dt is not None and start_dt > close_dt:
                        formula_errors.append(
                            f"{SHEET_RESUMEN}!B{r}:C{r}: Fecha Inicio ({start_dt.isoformat()}) "
                            f"es posterior a Fecha Cierre ({close_dt.isoformat()})."
                        )
                else:
                    close_str = str(raw_close or "").strip()
                    if close_str and close_str.lower() != "en curso":
                        formula_errors.append(
                            f"{SHEET_RESUMEN}!C{r}: El corte pendiente {corte_label!r} "
                            f"debe indicar 'En curso' (encontrado {raw_close!r})."
                        )
    finally:
        wb_formulas.close()
        wb_values.close()

    transactions, cuts = load_workbook_state(xlsx_path, default_new_rate)
    for idx, tx in enumerate(transactions, start=2):
        cat, _ = classify_transaction(tx.estado, tx.tipo)
        if cat == Category.OTHER:
            unclassified_rows.append(idx)

    summaries = summarize_cuts(transactions, cuts)
    conciliation = compute_conciliation(summaries)
    surveys, disq, disq_pct = compute_disqualification_metrics(transactions)

    diff_pts: int | None = None
    if platform_balance_pts is not None:
        diff_pts = platform_balance_pts - conciliation.saldo_teorico_pts

    return AuditReport(
        schema_migrated=schema_migrated,
        formula_errors=tuple(formula_errors),
        unclassified_rows=tuple(unclassified_rows),
        structural_warnings=tuple(structural_warnings),
        total_surveys=surveys,
        total_disqualified=disq,
        disqualification_rate_pct=disq_pct,
        theoretical_balance_pts=conciliation.saldo_teorico_pts,
        platform_balance_pts=platform_balance_pts,
        balance_diff_pts=diff_pts,
    )
