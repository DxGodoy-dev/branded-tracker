"""Rich terminal rendering and clean plain-text (.txt) export for 'branded diario'."""

from __future__ import annotations

from datetime import datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from branded_tracker.models import TWO_PLACES, WorkerDailyReport, WorkerDailyRow

_HEADERS: tuple[str, ...] = (
    "Fecha",
    "Enc.",
    "Pts Enc.",
    "No Cal.",
    "Pts NC",
    "PPQ",
    "Pts PPQ",
    "Rev.",
    "Pts Rev.",
    "Base Día",
    "Equiv. USD",
    "% Descalif.",
)

_EXCLUSION_NOTE = (
    "Nota: Solo Base del Trabajador (excluye retiros, bonos semanales/ranking "
    "y rechazadas sin crédito). PPQ = Profile Survey / Poll / Quick Question."
)


def _format_usd_signed(amount: Decimal) -> str:
    quantized = amount.quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
    sign = "-" if quantized < Decimal("0") else ""
    return f"{sign}${abs(quantized):,.2f}"


def _row_to_cells(row: WorkerDailyRow) -> tuple[str, ...]:
    fecha_cell = row.fecha.isoformat() if row.has_activity else f"{row.fecha.isoformat()} (-)"
    return (
        fecha_cell,
        f"{row.cant_encuestas:,}",
        f"{row.pts_encuestas:,}",
        f"{row.cant_no_calif:,}",
        f"{row.pts_no_calif:,}",
        f"{row.cant_perfil_poll_quick:,}",
        f"{row.pts_perfil_poll_quick:,}",
        f"{row.cant_reversiones:,}",
        f"{row.reversiones_pts:,}",
        f"{row.total_base_pts:,}",
        _format_usd_signed(row.equivalente_usd),
        f"{row.tasa_descalificacion_pct}%",
    )


def _totals_to_cells(report: WorkerDailyReport) -> tuple[str, ...]:
    if report.is_continuous:
        day_word = "día" if report.total_days == 1 else "días"
        total_label = f"TOTAL ({report.total_days} {day_word} | {report.active_days} con actividad)"
    else:
        total_label = f"TOTAL ({len(report.rows)} d)"
    return (
        total_label,
        f"{report.total_cant_encuestas:,}",
        f"{report.total_pts_encuestas:,}",
        f"{report.total_cant_no_calif:,}",
        f"{report.total_pts_no_calif:,}",
        f"{report.total_cant_perfil_poll_quick:,}",
        f"{report.total_pts_perfil_poll_quick:,}",
        f"{report.total_cant_reversiones:,}",
        f"{report.total_reversiones_pts:,}",
        f"{report.total_base_pts:,}",
        _format_usd_signed(report.total_equivalente_usd),
        f"{report.total_tasa_descalificacion_pct}%",
    )


def render_daily_report(console: Console, report: WorkerDailyReport) -> None:
    """Render the operational worker daily report using Rich."""
    if not report.rows:
        empty_body = (
            f"Sin actividad de base trabajador para el filtro: "
            f"[bold]{report.filter_spec.label}[/bold].\n\n"
            "Sugerencias: pruebe [cyan]--semana actual[/cyan], "
            "[cyan]--mes actual[/cyan] o [cyan]--todo[/cyan].\n"
            f"[dim]{_EXCLUSION_NOTE}[/dim]"
        )
        console.print(
            Panel(
                empty_body,
                title="Resumen Diario Operativo — Sin Registros",
                border_style="yellow",
            )
        )
        return

    table = Table(
        title=f"Resumen Diario Operativo (Base Trabajador) — {report.filter_spec.label}",
        border_style="cyan",
    )
    table.add_column("Fecha", style="bold", no_wrap=True)
    table.add_column("Enc.", justify="right")
    table.add_column("Pts Enc.", justify="right")
    table.add_column("No Cal.", justify="right")
    table.add_column("Pts NC", justify="right")
    table.add_column("PPQ", justify="right")
    table.add_column("Pts PPQ", justify="right")
    table.add_column("Rev.", justify="right")
    table.add_column("Pts Rev.", justify="right", style="red")
    table.add_column("Base Día", justify="right", style="bold")
    table.add_column("Equiv. USD", justify="right", style="bold green")
    table.add_column("% Descalif.", justify="right", style="yellow")

    for row in report.rows:
        cells = _row_to_cells(row)
        if row.has_activity:
            table.add_row(*cells)
        else:
            table.add_row(*(f"[dim]{cell}[/dim]" for cell in cells))

    table.add_section()
    totals = _totals_to_cells(report)
    table.add_row(*(f"[bold]{cell}[/bold]" for cell in totals))

    console.print(table)
    if report.is_continuous and report.active_days == 0:
        console.print(
            "[yellow]Aún no hay actividad de base trabajador registrada en este periodo "
            "(0 días con actividad).[/yellow]"
        )
    console.print(f"[dim]{_EXCLUSION_NOTE}[/dim]")
    if any(not row.has_activity for row in report.rows):
        console.print("[dim]Leyenda: (-) = Día calendario sin actividad de base trabajador.[/dim]")


def _format_txt_row(cells: tuple[str, ...], widths: list[int]) -> str:
    formatted: list[str] = []
    for idx, (cell, width) in enumerate(zip(cells, widths, strict=True)):
        aligned = cell.ljust(width) if idx == 0 else cell.rjust(width)
        formatted.append(aligned)
    return "| " + " | ".join(formatted) + " |"


def format_daily_report_txt(
    report: WorkerDailyReport,
    *,
    excel_name: str,
    generated_at: datetime,
) -> str:
    """Format the daily worker report as clean UTF-8 plain text with zero ANSI codes."""
    data_rows = [_row_to_cells(row) for row in report.rows]
    total_row = _totals_to_cells(report)
    all_rows = [_HEADERS, *data_rows, total_row]

    widths = [max(len(r[col_idx]) for r in all_rows) for col_idx in range(len(_HEADERS))]
    border = "+-" + "-+-".join("-" * w for w in widths) + "-+"

    lines = [
        "RESUMEN DIARIO OPERATIVO (BASE TRABAJADOR) - BRANDED TRACKER",
        f"Generado: {generated_at.strftime('%Y-%m-%d %H:%M:%S')}",
        f"Libro:    {excel_name}",
        f"Filtro:   {report.filter_spec.label}",
    ]
    if report.is_continuous:
        day_word = "día" if report.total_days == 1 else "días"
        inactive_days = report.total_days - report.active_days
        lines.append(
            f"Cobertura:{' '}{report.total_days} {day_word} calendario "
            f"({report.active_days} con actividad, {inactive_days} sin actividad)"
        )
    lines.extend(
        [
            (
                "Regla:    Solo Base del Trabajador "
                "(excluye retiros, bonos semanales/ranking y rechazadas sin crédito)"
            ),
            "",
            border,
            _format_txt_row(_HEADERS, widths),
            border,
        ]
    )
    for row_cells in data_rows:
        lines.append(_format_txt_row(row_cells, widths))
    lines.append(border)
    lines.append(_format_txt_row(total_row, widths))
    lines.append(border)
    lines.append("")
    lines.append("Abreviaturas: PPQ = Profile Survey / Poll / Quick Question; NC = No Calificadas.")
    if any(not row.has_activity for row in report.rows):
        lines.append("Leyenda: (-) = Día calendario sin actividad de base trabajador.")
    return "\n".join(lines) + "\n"


def save_daily_report_txt(
    report: WorkerDailyReport,
    reports_dir: Path,
    *,
    excel_name: str,
    now: datetime | None = None,
) -> Path:
    """Write plain-text timestamped daily report to reports_dir and return its path."""
    ts = now if now is not None else datetime.now()
    reports_dir.mkdir(parents=True, exist_ok=True)
    filename = f"resumen_diario_{report.filter_spec.slug}_{ts.strftime('%Y%m%d_%H%M%S')}.txt"
    out_path = reports_dir / filename
    content = format_daily_report_txt(report, excel_name=excel_name, generated_at=ts)
    out_path.write_text(content, encoding="utf-8")
    return out_path
