"""Interactive Rich CLI for branded-tracker (estado, cargar, diario, corte, auditar, config)."""

from __future__ import annotations

import contextlib
import io
import os
import re
import shlex
import subprocess
import sys
import tempfile
from collections import Counter
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Annotated, TextIO

import typer
from rich.console import Console
from rich.markup import escape
from rich.panel import Panel
from rich.table import Table
from rich.text import Text

from branded_tracker.config import (
    ENV_CONFIG_PATH_VAR,
    AppConfig,
    ConfigSource,
    get_user_config_file,
    get_user_data_dir,
    load_app_config,
    load_app_config_for_source,
    write_global_config,
)
from branded_tracker.deduplicator import deduplicate_batch
from branded_tracker.excel_repo import (
    append_transactions,
    audit_workbook,
    close_pending_cut,
    load_workbook_state,
    sync_workbook_copy,
)
from branded_tracker.models import (
    POINTS_PER_USD,
    TWO_PLACES,
    AlertEvaluation,
    Category,
    CutRateInfo,
    CutSummary,
    DateGapWarning,
    DeduplicationResult,
    ParsedRecord,
    RejectionResolution,
    StoredTransaction,
    TransactionStatus,
    WeekOption,
    parse_decimal_strict,
)
from branded_tracker.parser import ParseError, parse_raw_transactions
from branded_tracker.reports import render_daily_report, save_daily_report_txt
from branded_tracker.rules import (
    build_daily_breakdowns,
    build_worker_daily_report,
    classify_rejected_records,
    classify_transaction,
    compute_conciliation,
    compute_cut_elapsed_days,
    compute_projected_close_date,
    detect_date_gap,
    evaluate_threshold_alert,
    format_cut_label,
    list_available_weeks,
    resolve_cut_rate,
    resolve_date_filter,
    summarize_cuts,
    validate_exclusive_date_filters,
)

PromptFunc = Callable[[str], str]
_STRICT_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def _current_date() -> date:
    """Return current calendar date (isolated helper for deterministic CLI tests)."""
    return date.today()


def _format_days_count(days: int, *, elapsed: bool = False) -> str:
    if elapsed:
        return "1 día transcurrido" if days == 1 else f"{days} días transcurridos"
    return "1 día" if days == 1 else f"{days} días"


def _parse_strict_iso_date(raw: str) -> date:
    cleaned = raw.strip()
    if not _STRICT_ISO_DATE_RE.match(cleaned):
        msg = f"Fecha de cierre inválida: {raw!r}. Use formato estricto YYYY-MM-DD."
        raise ValueError(msg)
    try:
        return date.fromisoformat(cleaned)
    except ValueError as exc:
        msg = f"Fecha de cierre inexistente en calendario: {raw!r}."
        raise ValueError(msg) from exc


def _format_rate_pct(rate: Decimal) -> str:
    pct = (rate * Decimal("100")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    if pct == pct.to_integral_value():
        return f"{int(pct)}%"
    return f"{pct}%"


def _format_usd(amount: Decimal) -> str:
    quantized = amount.quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
    sign = "-" if quantized < Decimal("0") else ""
    return f"{sign}${abs(quantized):,.2f}"


class _InteractivePrompter:
    """Line prompter that falls back to /dev/tty on POSIX when stdin was piped."""

    def __init__(self, console: Console, custom_prompt: PromptFunc | None = None) -> None:
        self._console = console
        self._custom_prompt = custom_prompt
        self._tty_stream: TextIO | None = None

    def ask(self, prompt_label: str) -> str:
        if self._custom_prompt is not None:
            self._console.print(prompt_label, end="")
            return self._custom_prompt(prompt_label)

        if sys.stdin.isatty():
            return str(self._console.input(prompt_label))

        if self._tty_stream is None and os.name == "posix":
            try:
                self._tty_stream = open("/dev/tty", encoding="utf-8")  # noqa: SIM115
            except OSError:
                self._tty_stream = None

        if self._tty_stream is not None:
            self._console.print(prompt_label, end="")
            line = self._tty_stream.readline()
            if not line:
                raise EOFError("Entrada interactiva cerrada.")
            return line.rstrip("\r\n")

        self._console.print(prompt_label, end="")
        line = sys.stdin.readline()
        if not line:
            raise EOFError("No hay canal interactivo disponible para confirmación HITL.")
        return line.rstrip("\r\n")

    def ask_confirm(self, question: str, *, default: bool = False) -> bool:
        """Prompt for a yes/no confirmation, displaying options and looping on invalid input."""
        raw_suffix = "[S/n, Enter=Sí]" if default else "[s/N, Enter=No]"
        suffix = escape(raw_suffix)
        default_word = "Sí" if default else "No"
        prompt_label = f"{question} {suffix}: "

        while True:
            raw = self.ask(prompt_label).strip()
            lowered = raw.lower()
            if not lowered:
                return default
            if lowered in ("s", "si", "sí", "y", "yes"):
                return True
            if lowered in ("n", "no"):
                return False
            self._console.print(
                f"[red]Entrada no válida ({raw!r}). Responda 's' (sí), 'n' (no) "
                f"o presione Enter para {default_word}.[/red]"
            )

    @staticmethod
    def _format_choice_keys(keys: Sequence[str]) -> tuple[str, str]:
        numeric_keys = [k for k in keys if k.isdigit()]
        non_numeric_keys = [k for k in keys if not k.isdigit()]
        if len(numeric_keys) > 5 and numeric_keys == [
            str(i) for i in range(1, len(numeric_keys) + 1)
        ]:
            compact = [f"1..{len(numeric_keys)}", *non_numeric_keys]
            return "/".join(compact), ", ".join(compact)
        return "/".join(keys), ", ".join(keys)

    def ask_choice(
        self,
        question: str,
        valid_choices: Mapping[str, str],
        *,
        default: str,
    ) -> str:
        """Prompt for one of valid_choices, displaying options and default on Enter."""
        normalized = {k.lower(): v for k, v in valid_choices.items()}
        default_key = default.lower()
        keys_joined, opts_list = self._format_choice_keys(list(valid_choices.keys()))
        default_desc = normalized.get(default_key, default_key)
        hint = escape(f"[{keys_joined}, Enter={default_key} ({default_desc})]")
        prompt_label = f"{question} {hint}: "

        while True:
            raw = self.ask(prompt_label).strip()
            lowered = raw.lower()
            if not lowered:
                return default_key
            if lowered in normalized:
                return lowered
            self._console.print(
                f"[red]Opción no válida ({raw!r}). Ingrese una opción válida ({opts_list}) "
                f"o presione Enter para {default_key}.[/red]"
            )

    def ask_optional_decimal(
        self,
        question: str,
        *,
        default: Decimal,
        min_exclusive: Decimal = Decimal("0"),
    ) -> Decimal:
        """Prompt for a positive Decimal amount, or return default on empty Enter."""
        default_fmt = _format_usd(default)
        hint = escape(f"[monto > {min_exclusive:.2f}, ej. 25.00 | Enter={default_fmt} exacto]")
        prompt_label = f"{question} {hint}: "

        while True:
            raw = self.ask(prompt_label).strip()
            if not raw:
                return default
            try:
                parsed = parse_decimal_strict(raw).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
            except ValueError:
                self._console.print(
                    f"[red]Monto no válido ({raw!r}). Ingrese un importe positivo en USD "
                    f"(ej. 25.00) o presione Enter para usar {default_fmt}.[/red]"
                )
                continue

            if parsed <= min_exclusive:
                self._console.print(
                    f"[red]El monto debe ser mayor que {_format_usd(min_exclusive)} USD "
                    f"(ej. 25.00), o presione Enter para usar {default_fmt}.[/red]"
                )
                continue
            return parsed

    def ask_optional_int(self, question: str, *, min_value: int = 0) -> int | None:
        """Prompt for an optional integer >= min_value, returning None on empty Enter."""
        hint = escape(f"[entero >= {min_value}, ej. 1532 | Enter=omitir]")
        prompt_label = f"{question} {hint}: "

        while True:
            raw = self.ask(prompt_label).strip()
            if not raw:
                return None
            cleaned = raw.replace(",", "").strip()
            try:
                value = int(cleaned)
            except ValueError:
                self._console.print(
                    f"[red]Valor no válido ({raw!r}). Ingrese puntos enteros >= {min_value} "
                    "(ej. 1532) o presione Enter para omitir.[/red]"
                )
                continue

            if value < min_value:
                self._console.print(
                    f"[red]El valor debe ser >= {min_value} (ej. 1532), "
                    "o presione Enter para omitir.[/red]"
                )
                continue
            return value

    def close(self) -> None:
        if self._tty_stream is not None:
            self._tty_stream.close()
            self._tty_stream = None


def _render_anchor_table(console: Console, transactions: Sequence[StoredTransaction]) -> None:
    """Render the last 3 stored transactions as visual anchor."""
    if not transactions:
        console.print(
            Panel(
                "El libro Excel aún no tiene transacciones registradas (carga inicial).",
                title="Punto de Anclaje (Últimas Filas)",
                border_style="cyan",
            )
        )
        return

    tail = transactions[-3:]
    table = Table(title="Punto de Anclaje — Últimas 3 Filas Registradas", border_style="cyan")
    table.add_column("Fila", justify="right", style="dim")
    table.add_column("Fecha", style="bold")
    table.add_column("Estado")
    table.add_column("Tipo", style="cyan")
    table.add_column("Detalles")
    table.add_column("Monto", justify="right")
    table.add_column("Corte", style="magenta")

    for tx in tail:
        monto = (
            _format_usd(tx.retiro_usd) if tx.retiro_usd is not None else f"{tx.puntos or 0:,} pts"
        )
        table.add_row(
            str(tx.row_number),
            tx.fecha.isoformat(),
            tx.estado.value,
            tx.tipo,
            tx.detalles,
            monto,
            tx.corte,
        )
    console.print(table)


def _build_ascii_bar(ratio: Decimal, width: int = 30) -> str:
    clamped = min(Decimal("1"), max(Decimal("0"), ratio))
    filled = int((clamped * Decimal(width)).to_integral_value(rounding=ROUND_HALF_UP))
    return "█" * filled + "░" * (width - filled)


def _render_progress_and_alerts(
    console: Console,
    evaluation: AlertEvaluation,
    *,
    elapsed_days: int | None = None,
    previous_paid_summary: CutSummary | None = None,
) -> None:
    """Render progress bar toward $100 USD and trigger primary/secondary alerts."""
    pct_num = (evaluation.progress_ratio * Decimal("100")).quantize(
        Decimal("0.1"), rounding=ROUND_HALF_UP
    )
    bar = _build_ascii_bar(evaluation.progress_ratio)
    rate_str = _format_rate_pct(evaluation.tasa)
    comision_fmt = _format_usd(evaluation.comision_acumulada_usd)

    if evaluation.fecha_inicio is not None:
        days_suffix = (
            f" ({_format_days_count(elapsed_days, elapsed=True)})"
            if elapsed_days is not None
            else ""
        )
        date_line = (
            f"Inicio: [bold]{evaluation.fecha_inicio.isoformat()}[/bold] | "
            f"Cierre: [bold]En curso[/bold]{days_suffix}"
        )
    else:
        date_line = "Inicio: [dim]Sin registros aún[/dim] | Cierre: [bold]En curso[/bold]"

    progress_lines = [
        f"[bold]{evaluation.corte}[/bold] (Tasa activa: [bold cyan]{rate_str}[/bold cyan])",
        date_line,
        f"[{bar}] [bold]{pct_num}%[/bold] hacia {_format_usd(evaluation.threshold_usd)} USD",
        (
            f"Base Neta Trabajador: [bold]{evaluation.base_trabajador_pts:,}[/bold] / "
            f"{evaluation.threshold_pts:,} pts "
            f"({_format_usd(evaluation.base_trabajador_usd)} USD)"
        ),
        f"Comisión acumulada ({rate_str}): [bold green]{comision_fmt} USD[/bold green]",
        (
            f"Producción Neta Total (con bonos propios): "
            f"{evaluation.produccion_total_pts:,} pts "
            f"({_format_usd(evaluation.produccion_total_usd)} USD)"
        ),
    ]
    if (
        previous_paid_summary is not None
        and previous_paid_summary.fecha_inicio is not None
        and previous_paid_summary.fecha_cierre is not None
    ):
        progress_lines.append(
            f"[dim]Último corte cerrado: {previous_paid_summary.corte} "
            f"({previous_paid_summary.fecha_inicio.isoformat()} a "
            f"{previous_paid_summary.fecha_cierre.isoformat()})[/dim]"
        )
    console.print(
        Panel(
            "\n".join(progress_lines),
            title="Progreso del Corte Pendiente",
            border_style="blue",
        )
    )

    if evaluation.worker_goal_reached:
        alert_body = (
            f"[bold green]¡META ALCANZADA EN {evaluation.corte.upper()}![/bold green]\n\n"
            f"• Base Neta Trabajador: [bold]{evaluation.base_trabajador_pts:,} pts "
            f"({_format_usd(evaluation.base_trabajador_usd)} USD)[/bold]\n"
            f"• Comisión exacta ({rate_str}): "
            f"[bold yellow]{comision_fmt} USD[/bold yellow]\n\n"
            "Sugerencia: ejecute [bold cyan]uv run branded corte[/bold cyan] "
            "para liquidar y abrir el siguiente corte."
        )
        console.print(
            Panel(
                alert_body,
                title="ALERTA DE META (>= $100.00 USD BASE TRABAJADOR)",
                border_style="bold green",
            )
        )
    elif evaluation.total_only_reached:
        faltante_pts = max(0, evaluation.threshold_pts - evaluation.base_trabajador_pts)
        faltante_usd = Decimal(faltante_pts) / POINTS_PER_USD
        secondary_body = (
            "La [bold]Producción Neta Total[/bold] del corte ya alcanzó o superó la meta "
            f"([bold]{evaluation.produccion_total_pts:,} pts / "
            f"{_format_usd(evaluation.produccion_total_usd)} USD[/bold]) "
            "gracias a los bonos propios,\n"
            "pero la [bold]Base Neta Trabajador[/bold] se ubica aún en "
            f"[bold]{evaluation.base_trabajador_pts:,} pts "
            f"({_format_usd(evaluation.base_trabajador_usd)} USD)[/bold].\n"
            f"Faltan [bold yellow]{faltante_pts:,} pts "
            f"({_format_usd(faltante_usd)} USD)[/bold yellow] "
            "de base trabajador para alcanzar los $100.00 USD del operador."
        )
        console.print(
            Panel(
                secondary_body,
                title="Aviso Informativo: Meta Total vs Base Trabajador",
                border_style="yellow",
            )
        )


def _read_raw_input_via_editor(config: AppConfig) -> str:
    """Open $VISUAL / $EDITOR / config.default_editor on an empty temp file."""
    editor_raw = (
        os.environ.get("VISUAL", "").strip()
        or os.environ.get("EDITOR", "").strip()
        or config.default_editor
    )
    cmd_parts = shlex.split(editor_raw, posix=(os.name != "nt"))
    if os.name == "nt":
        cmd_parts = [part.strip('"').strip("'") for part in cmd_parts]
    if not cmd_parts:
        cmd_parts = [config.default_editor]

    with tempfile.NamedTemporaryFile(
        mode="w",
        suffix=".txt",
        prefix="branded_paste_",
        encoding="utf-8",
        delete=False,
    ) as tmp_file:
        tmp_path = Path(tmp_file.name)

    try:
        completed = subprocess.run([*cmd_parts, str(tmp_path)], check=False)
        if completed.returncode != 0:
            msg = f"El editor {cmd_parts[0]!r} finalizó con código {completed.returncode}."
            raise RuntimeError(msg)
        return tmp_path.read_text(encoding="utf-8")
    finally:
        tmp_path.unlink(missing_ok=True)


def _resolve_ambiguous_records(
    console: Console,
    prompter: _InteractivePrompter,
    dedup: DeduplicationResult,
) -> list[ParsedRecord] | None:
    """Prompt HITL to include, omit, or review ambiguous records individually.

    Returns list of accepted ambiguous records, or None if the user cancels the operation.
    """
    if not dedup.ambiguous_records:
        return []

    reason_msg = dedup.ambiguous_reason or "Registros requieren verificación manual."
    console.print(
        Panel(
            f"[bold yellow]{reason_msg}[/bold yellow]",
            title=f"Revisión Manual HITL ({len(dedup.ambiguous_records)} casos ambiguos)",
            border_style="yellow",
        )
    )

    amb_table = Table(title="Registros Ambiguos Detectados", border_style="yellow")
    amb_table.add_column("#", justify="right")
    amb_table.add_column("Fecha")
    amb_table.add_column("Estado")
    amb_table.add_column("Tipo")
    amb_table.add_column("Detalles")
    amb_table.add_column("Monto", justify="right")

    for idx, rec in enumerate(dedup.ambiguous_records, start=1):
        monto = (
            _format_usd(rec.retiro_usd)
            if rec.retiro_usd is not None
            else f"{rec.puntos or 0:,} pts"
        )
        amb_table.add_row(
            str(idx),
            rec.fecha.isoformat(),
            rec.estado.value,
            rec.tipo,
            rec.detalles,
            monto,
        )
    console.print(amb_table)

    console.print(
        "  [bold]Opciones:[/bold] "
        + escape("[1] Incluir todos  |  [2] Omitir todos  |  ")
        + escape("[3] Revisar uno por uno  |  [c] Cancelar carga")
    )
    choice = prompter.ask_choice(
        "[bold yellow]¿Cómo procesar los casos ambiguos?[/bold yellow]",
        {
            "1": "Incluir todos",
            "2": "Omitir todos",
            "3": "Revisar uno por uno",
            "c": "Cancelar carga",
        },
        default="3",
    )
    if choice == "1":
        return list(dedup.ambiguous_records)
    if choice == "2":
        return []
    if choice == "c":
        return None

    accepted: list[ParsedRecord] = []
    for idx, rec in enumerate(dedup.ambiguous_records, start=1):
        if prompter.ask_confirm(
            f"  ¿Incluir #{idx} ({rec.fecha.isoformat()} | {rec.tipo} | {rec.puntos or 0} pts)?",
            default=False,
        ):
            accepted.append(rec)
    return accepted


def _confirm_empty_or_missing_workbook(
    console: Console,
    prompter: _InteractivePrompter,
    excel_path: Path,
    *,
    file_exists: bool,
) -> bool:
    """Warn and require explicit confirmation before loading into a missing or empty workbook."""
    resolved_path = escape(str(excel_path.resolve()))
    if not file_exists:
        title = "ALERTA: Archivo Excel No Encontrado"
        border_style = "bold red"
        motivo = "Archivo no encontrado en la ruta configurada."
    else:
        title = "ALERTA: Libro Excel Sin Transacciones"
        border_style = "bold yellow"
        motivo = "Libro existente sin transacciones registradas (0 filas en 'Transacciones')."

    warning_body = (
        f"[bold]Ruta absoluta buscada:[/bold] [cyan]{resolved_path}[/cyan]\n"
        f"[bold]Motivo:[/bold] {motivo}\n\n"
        "[bold red]Riesgo operativo:[/bold red] Continuar iniciará un historial nuevo desde "
        "[bold]Corte 1 (Pendiente)[/bold] sin historial previo, lo que puede provocar descuadres "
        "de saldo y deshabilita la detección de reversiones ([bold]Rejected (Reversión)[/bold]) "
        "y la deduplicación contra registros anteriores.\n"
        "[dim]Sugerencia: verifique 'excel_path' con [cyan]branded config[/cyan] "
        "o en su config.json.[/dim]"
    )
    console.print(Panel(warning_body, title=title, border_style=border_style))
    return prompter.ask_confirm(
        "[bold yellow]¿Desea continuar e iniciar una carga desde cero en "
        "Corte 1 (Pendiente)?[/bold yellow]",
        default=False,
    )


def _render_rejection_summary_panel(
    console: Console,
    resolutions: Sequence[RejectionResolution],
) -> None:
    """Render mandatory summary panel for automatically classified Rejected surveys."""
    if not resolutions:
        return

    reversals = [
        res for res in resolutions if res.resolved_status == TransactionStatus.REJECTED_REVERSAL
    ]
    no_credit = [
        res for res in resolutions if res.resolved_status == TransactionStatus.REJECTED_NO_CREDIT
    ]

    lines: list[str] = []
    if reversals:
        total_rev_pts = sum(res.record.puntos or 0 for res in reversals)
        lines.append(
            f"[bold red]Desacreditadas automáticamente — Rejected (Reversión) "
            f"({len(reversals)} | -{total_rev_pts:,} pts en base trabajador):[/bold red]"
        )
        for res in reversals:
            taken_str = res.taken_on_date.isoformat() if res.taken_on_date is not None else "N/A"
            pts = res.record.puntos or 0
            origin = escape(res.match_source or "Historial previo")
            lines.append(
                f"  • Rechazo [bold]{res.record.fecha.isoformat()}[/bold] | "
                f"Taken On [bold]{taken_str}[/bold] | "
                f"[bold red]-{pts:,} pts[/bold red] | Origen: [cyan]{origin}[/cyan]"
            )

    if no_credit:
        if lines:
            lines.append("")
        lines.append(
            f"[bold yellow]Ignoradas automáticamente — Rejected (Sin crédito) "
            f"({len(no_credit)} | impacto 0 pts):[/bold yellow]"
        )
        for res in no_credit:
            taken_str = res.taken_on_date.isoformat() if res.taken_on_date is not None else "N/A"
            pts = res.record.puntos or 0
            reason_safe = escape(res.reason)
            lines.append(
                f"  • Rechazo [bold]{res.record.fecha.isoformat()}[/bold] | "
                f"Taken On [bold]{taken_str}[/bold] | "
                f"{pts:,} pts (0 pts) | {reason_safe}"
            )

    console.print(
        Panel(
            "\n".join(lines),
            title=f"Clasificación Automática de Encuestas Rechazadas ({len(resolutions)})",
            border_style="bold magenta",
        )
    )


def _render_date_gap_warning(console: Console, gap: DateGapWarning) -> None:
    """Render non-blocking yellow advisory when calendar days are missing between loads."""
    if gap.missing_days == 1:
        missing_desc = (
            f"[bold yellow]1 día calendario[/bold yellow] ({gap.missing_start.isoformat()})"
        )
    else:
        missing_desc = (
            f"[bold yellow]{gap.missing_days} días calendario[/bold yellow] "
            f"(del [bold]{gap.missing_start.isoformat()}[/bold] "
            f"al [bold]{gap.missing_end.isoformat()}[/bold])"
        )

    body = (
        f"• Última fecha registrada en Excel: [bold]{gap.last_excel_date.isoformat()}[/bold]\n"
        f"• Primera fecha del lote nuevo:     [bold]{gap.first_new_date.isoformat()}[/bold]\n"
        f"• Días omitidos sin registros:      {missing_desc}\n\n"
        "No se detectó ancla contigua contra la cola del Excel; verifique si faltó copiar "
        "una página intermedia en Branded Surveys.\n"
        "[dim]Aviso informativo (no bloqueante): si el trabajador descansó esos días, "
        "puede confirmar el guardado normalmente.[/dim]"
    )
    console.print(
        Panel(
            body,
            title="Aviso: Posible Salto de Días Entre Cargas (Gap Warning)",
            border_style="yellow",
        )
    )


def _find_or_open_pending_cut(
    cut_rates: Sequence[CutRateInfo],
    default_new_rate: Decimal,
) -> tuple[CutRateInfo, list[CutRateInfo]]:
    """Return active pending cut and updated CutRateInfo list."""
    cuts = list(cut_rates)
    for cut in cuts:
        if not cut.pagado:
            return cut, cuts

    next_num = (max(c.numero for c in cuts) + 1) if cuts else 1
    next_rate = resolve_cut_rate(next_num, None, default_new_rate)
    new_cut = CutRateInfo(
        corte=format_cut_label(next_num, False),
        numero=next_num,
        pagado=False,
        tasa=next_rate,
    )
    cuts.append(new_cut)
    return new_cut, cuts


def _render_balance_check(
    console: Console,
    theoretical_pts: int,
    platform_pts: int,
) -> None:
    diff = platform_pts - theoretical_pts
    diff_usd = Decimal(diff) / POINTS_PER_USD
    theo_usd = Decimal(theoretical_pts) / POINTS_PER_USD
    plat_usd = Decimal(platform_pts) / POINTS_PER_USD

    if diff == 0:
        console.print(
            Panel(
                f"[bold green]CUADRE EXACTO:[/bold green] Saldo teórico y plataforma coinciden en "
                f"[bold]{theoretical_pts:,} pts ({_format_usd(theo_usd)} USD)[/bold].",
                title="Conciliación de Saldo",
                border_style="green",
            )
        )
    else:
        sign = "+" if diff > 0 else ""
        console.print(
            Panel(
                f"Saldo Teórico Excel: [bold]{theoretical_pts:,} pts "
                f"({_format_usd(theo_usd)} USD)[/bold]\n"
                f"Saldo Plataforma:    [bold]{platform_pts:,} pts "
                f"({_format_usd(plat_usd)} USD)[/bold]\n"
                f"Diferencia detectada: [bold yellow]{sign}{diff:,} pts "
                f"({_format_usd(diff_usd)} USD)[/bold yellow]",
                title="Descuadre de Conciliación Detectado",
                border_style="yellow",
            )
        )


def cmd_cargar(
    *,
    file: str | None,
    saldo: int | None,
    config: AppConfig,
    console: Console,
    prompter: _InteractivePrompter,
    stdin_text: str | None = None,
) -> int:
    """Execute 'branded cargar' workflow."""
    file_exists = config.excel_path.exists()
    existing_txs, cut_rates = load_workbook_state(config.excel_path, config.default_commission_rate)
    if (not file_exists or not existing_txs) and not _confirm_empty_or_missing_workbook(
        console,
        prompter,
        config.excel_path,
        file_exists=file_exists,
    ):
        console.print(
            "[yellow]Carga abortada; no se abrió el editor ni se crearon "
            "archivos ni respaldos.[/yellow]"
        )
        return 0
    _render_anchor_table(console, existing_txs)

    if file is not None:
        file_path = Path(file)
        if not file_path.exists():
            console.print(f"[bold red]Error:[/bold red] Archivo no encontrado: {file_path}")
            return 1
        raw_text = file_path.read_text(encoding="utf-8")
    elif stdin_text is not None:
        raw_text = stdin_text
    elif not sys.stdin.isatty():
        raw_text = sys.stdin.read()
    else:
        try:
            raw_text = _read_raw_input_via_editor(config)
        except (OSError, RuntimeError) as exc:
            console.print(f"[bold red]Error al abrir el editor:[/bold red] {exc}")
            return 1

    if not raw_text.strip():
        console.print(
            "[yellow]Entrada vacía; operación cancelada sin cambios en el Excel.[/yellow]"
        )
        return 0

    anchor_date: date | None = existing_txs[-1].fecha if existing_txs else None
    try:
        parsed_records = parse_raw_transactions(raw_text, anchor_date=anchor_date)
    except ParseError as exc:
        console.print(
            Panel(f"[bold red]{exc}[/bold red]", title="Error de Parseo", border_style="red")
        )
        return 1

    if not parsed_records:
        console.print("[yellow]No se encontraron transacciones válidas en la entrada.[/yellow]")
        return 0

    dedup = deduplicate_batch(parsed_records, existing_txs)

    accepted_ambiguous = _resolve_ambiguous_records(console, prompter, dedup)
    if accepted_ambiguous is None:
        console.print("[yellow]Operación cancelada por el usuario.[/yellow]")
        return 0

    merged_candidates = sorted(
        [*accepted_ambiguous, *dedup.new_records],
        key=lambda r: r.fecha,
    )
    resolved_new, rejection_resolutions = classify_rejected_records(merged_candidates, existing_txs)

    # HITL Summary Barrier
    summary_table = Table(title="Resumen de Deduplicación (Barrera HITL)", border_style="blue")
    summary_table.add_column("Concepto")
    summary_table.add_column("Cantidad", justify="right", style="bold")
    summary_table.add_row("Total registros leídos", str(len(parsed_records)))
    summary_table.add_row("Omitidos Capa 1 (intra-pegado)", str(len(dedup.layer1_omitted)))
    summary_table.add_row("Omitidos Capa 2 (solapamiento Excel)", str(len(dedup.layer2_omitted)))
    summary_table.add_row(
        "Casos ambiguos aceptados manualmente",
        f"{len(accepted_ambiguous)} / {len(dedup.ambiguous_records)}",
    )
    summary_table.add_row(
        "Filas nuevas listas para insertar",
        f"[green]{len(resolved_new)}[/green]",
    )
    summary_table.add_row("Estrategia utilizada", dedup.strategy_used)
    console.print(summary_table)

    if dedup.anchor_matched and dedup.strategy_used == "tail_anchor":
        console.print(
            f"[dim]Ancla contigua diversa verificada en cola de Excel: "
            f"{len(dedup.anchor_matched)} filas (filas Excel "
            f"{dedup.anchor_matched[0].row_number}..{dedup.anchor_matched[-1].row_number}).[/dim]"
        )

    if not resolved_new:
        console.print(
            "[bold yellow]No hay filas nuevas por insertar; "
            "el archivo Excel no fue modificado.[/bold yellow]"
        )
        if existing_txs:
            summaries = summarize_cuts(existing_txs, cut_rates)
            conciliation = compute_conciliation(summaries)
            if saldo is not None:
                _render_balance_check(console, conciliation.saldo_teorico_pts, int(saldo))
            pending_summaries = [s for s in summaries if "Pendiente" in s.corte]
            if pending_summaries:
                pending_sum = pending_summaries[-1]
                paid_summaries = [s for s in summaries if "(Pagado)" in s.corte]
                last_cut_tx = max(
                    (tx.fecha for tx in existing_txs if tx.corte == pending_sum.corte),
                    default=None,
                )
                elapsed = compute_cut_elapsed_days(
                    pending_sum.fecha_inicio,
                    pending_sum.fecha_cierre,
                    last_tx_date=last_cut_tx,
                    reference_date=_current_date(),
                )
                alert_eval = evaluate_threshold_alert(pending_sum, config.alert_threshold_usd)
                _render_progress_and_alerts(
                    console,
                    alert_eval,
                    elapsed_days=elapsed,
                    previous_paid_summary=paid_summaries[-1] if paid_summaries else None,
                )
        return 0

    preview_table = Table(title="Vista Previa de Filas Nuevas a Guardar", border_style="green")
    preview_table.add_column("#", justify="right", style="dim")
    preview_table.add_column("Fecha")
    preview_table.add_column("Estado")
    preview_table.add_column("Tipo", style="cyan")
    preview_table.add_column("Detalles")
    preview_table.add_column("Monto", justify="right")

    for idx, rec in enumerate(resolved_new, start=1):
        monto = (
            _format_usd(rec.retiro_usd)
            if rec.retiro_usd is not None
            else f"{rec.puntos or 0:,} pts"
        )
        preview_table.add_row(
            str(idx),
            rec.fecha.isoformat(),
            rec.estado.value,
            rec.tipo,
            rec.detalles,
            monto,
        )
    console.print(preview_table)

    if rejection_resolutions:
        _render_rejection_summary_panel(console, rejection_resolutions)

    date_gap = detect_date_gap(existing_txs, dedup, resolved_new)
    if date_gap is not None:
        _render_date_gap_warning(console, date_gap)

    confirmed = prompter.ask_confirm(
        f"[bold green]¿Confirmar escritura de {len(resolved_new)} filas en "
        f"{config.excel_path.name}?[/bold green]",
        default=False,
    )
    if not confirmed:
        console.print("[yellow]Escritura cancelada; el archivo Excel permanece intacto.[/yellow]")
        return 0

    pending_cut, updated_cuts = _find_or_open_pending_cut(cut_rates, config.default_commission_rate)
    start_row = len(existing_txs) + 2
    txs_to_append = [
        StoredTransaction(
            row_number=start_row + offset,
            fecha=rec.fecha,
            estado=rec.estado,
            tipo=rec.tipo,
            detalles=rec.detalles,
            puntos=rec.puntos,
            retiro_usd=rec.retiro_usd,
            corte=pending_cut.corte,
            pago_corte_usd=None,
        )
        for offset, rec in enumerate(resolved_new)
    ]

    backup_path = append_transactions(
        config.excel_path,
        config.backup_dir,
        txs_to_append,
        updated_cuts,
    )
    if backup_path is not None:
        console.print(f"[dim]Respaldo creado en: {backup_path}[/dim]")
    console.print(
        f"[bold green]Se guardaron {len(txs_to_append)} transacciones en "
        f"{config.excel_path.name} ({pending_cut.corte}).[/bold green]"
    )
    _run_and_render_sync_copy(config, console)

    final_txs, final_cuts = load_workbook_state(config.excel_path, config.default_commission_rate)
    summaries = summarize_cuts(final_txs, final_cuts)
    conciliation = compute_conciliation(summaries)

    if saldo is not None:
        _render_balance_check(console, conciliation.saldo_teorico_pts, int(saldo))
    else:
        try:
            entered_saldo = prompter.ask_optional_int(
                "¿Verificar cuadre con saldo actual en Branded Surveys (pts)?"
            )
        except EOFError:
            entered_saldo = None
        if entered_saldo is not None:
            _render_balance_check(console, conciliation.saldo_teorico_pts, entered_saldo)

    pending_summary = next(
        (s for s in summaries if s.corte == pending_cut.corte),
        summaries[-1],
    )
    paid_summaries = [s for s in summaries if "(Pagado)" in s.corte]
    last_cut_tx = max(
        (tx.fecha for tx in final_txs if tx.corte == pending_summary.corte),
        default=None,
    )
    elapsed = compute_cut_elapsed_days(
        pending_summary.fecha_inicio,
        pending_summary.fecha_cierre,
        last_tx_date=last_cut_tx,
        reference_date=_current_date(),
    )
    alert_eval = evaluate_threshold_alert(pending_summary, config.alert_threshold_usd)
    _render_progress_and_alerts(
        console,
        alert_eval,
        elapsed_days=elapsed,
        previous_paid_summary=paid_summaries[-1] if paid_summaries else None,
    )
    return 0


def _render_corte_breakdown(
    console: Console,
    transactions: Sequence[StoredTransaction],
    cut_rates: Sequence[CutRateInfo],
    pending_summary: CutSummary,
    *,
    projected_close: date | None = None,
    cut_days: int | None = None,
) -> None:
    """Render daily and category breakdown for the active pending cut."""
    if pending_summary.fecha_inicio is not None and projected_close is not None:
        days_txt = f" ({_format_days_count(cut_days)})" if cut_days is not None else ""
        console.print(
            Panel(
                f"Inicio: [bold]{pending_summary.fecha_inicio.isoformat()}[/bold] | "
                f"Cierre proyectado: [bold]{projected_close.isoformat()}[/bold]{days_txt}",
                title=f"Periodo del Corte — {pending_summary.corte}",
                border_style="cyan",
            )
        )
    daily_rows = [
        d
        for d in build_daily_breakdowns(transactions, cut_rates)
        if d.corte == pending_summary.corte
    ]
    day_table = Table(
        title=f"Desglose Diario — {pending_summary.corte}",
        border_style="cyan",
    )
    day_table.add_column("Fecha", style="bold")
    day_table.add_column("Encuestas", justify="right")
    day_table.add_column("Pts Enc.", justify="right")
    day_table.add_column("No Calif.", justify="right")
    day_table.add_column("Pts NC", justify="right")
    day_table.add_column("Perfil/Poll", justify="right")
    day_table.add_column("Revers.", justify="right")
    day_table.add_column("Base Trab.", justify="right", style="bold")
    day_table.add_column("Comisión USD", justify="right", style="green")

    for d in daily_rows:
        day_table.add_row(
            d.fecha.isoformat(),
            str(d.cant_encuestas),
            f"{d.pts_encuestas:,}",
            str(d.cant_no_calif),
            f"{d.pts_no_calif:,}",
            f"{d.pts_perfil_poll_quick:,}",
            f"{d.reversiones_pts:,}",
            f"{d.total_base_trabajador_pts:,}",
            _format_usd(d.comision_dia_usd),
        )
    console.print(day_table)

    cat_pts: Counter[Category] = Counter()
    cat_cnt: Counter[Category] = Counter()
    for tx in transactions:
        if tx.corte != pending_summary.corte:
            continue
        cat, _ = classify_transaction(tx.estado, tx.tipo)
        cat_cnt[cat] += 1
        cat_pts[cat] += tx.puntos or 0

    cat_table = Table(
        title=f"Resumen por Categoría — {pending_summary.corte}",
        border_style="blue",
    )
    cat_table.add_column("Categoría / Concepto")
    cat_table.add_column("Cant.", justify="right")
    cat_table.add_column("Puntos / Monto", justify="right", style="bold")

    cat_table.add_row(
        "Encuestas aprobadas",
        str(cat_cnt[Category.SURVEY]),
        f"{cat_pts[Category.SURVEY]:,} pts",
    )
    cat_table.add_row(
        "No calificadas (Gift / Survey OQ)",
        str(cat_cnt[Category.DISQUALIFIED]),
        f"{cat_pts[Category.DISQUALIFIED]:,} pts",
    )
    cat_table.add_row(
        "Perfil / Poll / Quick",
        str(cat_cnt[Category.PROFILE_POLL_QUICK]),
        f"{cat_pts[Category.PROFILE_POLL_QUICK]:,} pts",
    )
    cat_table.add_row(
        "Reversiones (descuento)",
        str(cat_cnt[Category.REVERSAL]),
        f"{pending_summary.reversiones_pts:,} pts",
    )
    cat_table.add_row(
        "[bold]Base Neta Trabajador[/bold]",
        "—",
        f"[bold]{pending_summary.base_neta_trabajador_pts:,} pts[/bold]",
    )
    cat_table.add_row(
        f"[bold green]Comisión Exacta ({_format_rate_pct(pending_summary.tasa)})[/bold green]",
        "—",
        f"[bold green]{_format_usd(pending_summary.comision_calculada_usd)} USD[/bold green]",
    )
    console.print(cat_table)

    own_lines = [
        f"• Bonos Semanales / Ranking (propios): [bold]{pending_summary.bonos_pts:,} pts[/bold]",
        f"• Rechazadas Sin Crédito (impacto 0): {pending_summary.rechazadas_sin_credito_pts:,} pts",
        (
            f"• Producción Neta Total del Corte: [bold]{pending_summary.produccion_neta_pts:,} pts "
            f"({_format_usd(pending_summary.produccion_neta_usd)} USD)[/bold]"
        ),
        f"• Retiros Realizados en el Corte: {_format_usd(pending_summary.retiros_usd)} USD",
        (
            "• Ganancia Neta Propia Estimada: "
            f"[bold cyan]{_format_usd(pending_summary.ganancia_neta_propia_usd)} USD[/bold cyan]"
        ),
    ]
    console.print(
        Panel(
            "\n".join(own_lines),
            title="Conceptos Propios / Excluidos de Base Trabajador",
            border_style="magenta",
        )
    )


def cmd_corte(
    *,
    fecha_cierre: str | None,
    config: AppConfig,
    console: Console,
    prompter: _InteractivePrompter,
) -> int:
    """Execute 'branded corte' settlement workflow."""
    manual_close_date: date | None = None
    if fecha_cierre is not None:
        try:
            manual_close_date = _parse_strict_iso_date(fecha_cierre)
        except ValueError as exc:
            console.print(f"[bold red]Fecha de cierre inválida:[/bold red] {exc}")
            console.print(
                "[dim]Consulte [cyan]branded corte --help[/cyan] para ver el formato válido.[/dim]"
            )
            return 2

    if not config.excel_path.exists():
        console.print(
            Panel(
                f"No existe el archivo Excel en {config.excel_path}.",
                title="Sin Libro Contable",
                border_style="red",
            )
        )
        return 1

    transactions, cut_rates = load_workbook_state(config.excel_path, config.default_commission_rate)
    pending_cuts = [c for c in cut_rates if not c.pagado]
    if not pending_cuts:
        console.print(
            Panel(
                "No existe ningún corte en estado (Pendiente) por liquidar.",
                title="Sin Corte Pendiente",
                border_style="yellow",
            )
        )
        return 1

    active_cut = pending_cuts[-1]
    summaries = summarize_cuts(transactions, cut_rates)
    pending_summary = next(s for s in summaries if s.corte == active_cut.corte)

    if pending_summary.registros < 1:
        console.print(
            Panel(
                f"El corte [bold]{active_cut.corte}[/bold] tiene "
                "[bold]0 transacciones[/bold] registradas.\n"
                "Cargue transacciones con [cyan]branded cargar[/cyan] "
                "antes de ejecutar un cierre de corte.",
                title="Corte Vacío — Cierre Bloqueado",
                border_style="yellow",
            )
        )
        return 1

    default_close = compute_projected_close_date(transactions, active_cut.corte)
    projected_close = manual_close_date if manual_close_date is not None else default_close
    if pending_summary.fecha_inicio is not None and projected_close < pending_summary.fecha_inicio:
        console.print(
            f"[bold red]Fecha de cierre inválida:[/bold red] "
            f"{projected_close.isoformat()} es anterior a la fecha de inicio "
            f"del corte ({pending_summary.fecha_inicio.isoformat()})."
        )
        return 2
    if projected_close < default_close:
        console.print(
            f"[bold red]Fecha de cierre inválida:[/bold red] "
            f"{projected_close.isoformat()} es anterior a la última transacción "
            f"del corte ({default_close.isoformat()})."
        )
        return 2

    cut_days = compute_cut_elapsed_days(pending_summary.fecha_inicio, projected_close)
    _render_corte_breakdown(
        console,
        transactions,
        cut_rates,
        pending_summary,
        projected_close=projected_close,
        cut_days=cut_days,
    )

    exact_rounded = pending_summary.comision_calculada_usd.quantize(
        TWO_PLACES, rounding=ROUND_HALF_UP
    )
    pago_real_usd = prompter.ask_optional_decimal(
        "Ingrese monto real pagado en USD",
        default=exact_rounded,
    )

    bono_extra = pago_real_usd - pending_summary.comision_calculada_usd
    closed_label = format_cut_label(active_cut.numero, True)
    rate_label = _format_rate_pct(active_cut.tasa)
    period_line = (
        f"Periodo: Inicio [bold]{pending_summary.fecha_inicio.isoformat()}[/bold] | "
        f"Cierre proyectado: [bold]{projected_close.isoformat()}[/bold] "
        f"({_format_days_count(cut_days)})\n"
        if pending_summary.fecha_inicio is not None and cut_days is not None
        else ""
    )
    console.print(
        Panel(
            f"Corte a cerrar: [bold]{active_cut.corte}[/bold] -> "
            f"[bold green]{closed_label}[/bold green]\n"
            f"{period_line}"
            f"Comisión Calculada ({rate_label}): "
            f"{_format_usd(pending_summary.comision_calculada_usd)} USD\n"
            f"Pago Real a Registrar: [bold yellow]{_format_usd(pago_real_usd)} USD[/bold yellow]\n"
            "Bono Motivacional / Extra Otorgado (informativo, no descontable): "
            f"{_format_usd(bono_extra)} USD",
            title="Confirmación de Liquidación de Corte",
            border_style="green",
        )
    )

    if not prompter.ask_confirm("¿Confirmar cierre y liquidación del corte?", default=False):
        console.print("[yellow]Liquidación cancelada; el libro permanece sin cambios.[/yellow]")
        return 0

    backup_path = close_pending_cut(
        config.excel_path,
        config.backup_dir,
        active_cut.corte,
        pago_real_usd,
        config.default_commission_rate,
        fecha_cierre=projected_close,
    )
    next_cut_num = active_cut.numero + 1
    next_rate = resolve_cut_rate(next_cut_num, None, config.default_commission_rate)
    if backup_path is not None:
        console.print(f"[dim]Respaldo creado en: {backup_path}[/dim]")
    closed_range = (
        f" ({pending_summary.fecha_inicio.isoformat()} a {projected_close.isoformat()}, "
        f"{_format_days_count(cut_days)})"
        if pending_summary.fecha_inicio is not None and cut_days is not None
        else ""
    )
    console.print(
        Panel(
            f"• [bold green]{closed_label}[/bold green]{closed_range} cerrado con pago "
            f"{_format_usd(pago_real_usd)} USD.\n"
            f"• Habilitado [bold cyan]{format_cut_label(next_cut_num, False)}[/bold cyan] "
            f"— Inicio: [bold]{projected_close.isoformat()}[/bold] | "
            f"Cierre: [bold]En curso[/bold] | "
            f"Tasa activa: [bold]{_format_rate_pct(next_rate)}[/bold].",
            title="Corte Liquidado Exitosamente",
            border_style="bold green",
        )
    )
    _run_and_render_sync_copy(config, console)
    return 0


def _run_and_render_sync_copy(config: AppConfig, console: Console) -> None:
    """Execute optional sync_copy_path copy and render non-blocking status."""
    result = sync_workbook_copy(config.excel_path, config.sync_copy_path)
    if result is None:
        return
    if result.synced and result.destination is not None:
        dest_safe = escape(str(result.destination))
        console.print(f"[cyan]Copia sincronizada en:[/cyan] [bold]{dest_safe}[/bold]")
        return

    local_safe = escape(str(config.excel_path))
    reason_safe = escape(result.warning or "Error desconocido durante la sincronización.")
    console.print(
        Panel(
            f"El libro local ([bold]{local_safe}[/bold]) y su respaldo se guardaron "
            "correctamente, pero falló la copia automática de sincronización.\n\n"
            f"[bold yellow]Motivo:[/bold yellow] {reason_safe}",
            title="Aviso: Fallo en Copia de Sincronización (No Bloqueante)",
            border_style="yellow",
        )
    )


def _format_short_config_source(source: ConfigSource) -> str:
    labels = {
        ConfigSource.CLI_FLAG: "--config",
        ConfigSource.ENV_VAR: ENV_CONFIG_PATH_VAR,
        ConfigSource.USER_GLOBAL: "config global",
        ConfigSource.LOCAL_FALLBACK: "config local",
        ConfigSource.DEFAULTS: "defaults",
    }
    return labels[source]


def _format_config_source_label(source: ConfigSource) -> str:
    labels = {
        ConfigSource.CLI_FLAG: "Flag CLI (--config)",
        ConfigSource.ENV_VAR: f"Variable de entorno ({ENV_CONFIG_PATH_VAR})",
        ConfigSource.USER_GLOBAL: "Configuración global de usuario",
        ConfigSource.LOCAL_FALLBACK: "Fallback local (./config.json)",
        ConfigSource.DEFAULTS: "Valores por defecto (sin config.json)",
    }
    return labels[source]


def _render_active_paths_footer(config: AppConfig, console: Console) -> None:
    """Display discreet active workbook path and optional sync destination in 'branded estado'."""
    source_suffix = (
        f" (origen: {escape(_format_short_config_source(config.config_source))})"
        if config.config_source != ConfigSource.LOCAL_FALLBACK
        else ""
    )
    console.print(f"[dim]Libro activo: {escape(str(config.excel_path))}{source_suffix}[/dim]")
    if config.sync_copy_path is not None:
        console.print(f"[dim]Sync Drive: {escape(str(config.sync_copy_path))}[/dim]")


def _describe_disk_status(path: Path | None, *, kind: str) -> str:
    if path is None:
        return "[dim]Deshabilitado (null)[/dim]"
    if kind == "file":
        if path.is_file():
            return "[green]Existe (archivo)[/green]"
        if path.exists():
            return "[red]Conflicto (es directorio)[/red]"
        return "[yellow]No existe aún[/yellow]"
    if kind == "dir":
        if path.is_dir():
            return "[green]Existe (directorio)[/green]"
        if path.exists():
            return "[red]Conflicto (es archivo)[/red]"
        return "[yellow]No existe (se creará al usar)[/yellow]"
    if path.is_dir():
        return "[green]Existe (directorio)[/green]"
    if path.is_file():
        return "[green]Existe (archivo)[/green]"
    return "[yellow]No existe / sin montar[/yellow]"


def cmd_config_show(config: AppConfig, console: Console) -> int:
    """Execute read-only 'branded config' inspection."""
    cfg_file_txt = (
        escape(str(config.config_path))
        if config.config_path is not None
        else "[dim]Ninguno (valores por defecto)[/dim]"
    )
    env_txt = (
        escape(", ".join(config.env_overrides)) if config.env_overrides else "[dim]Ninguna[/dim]"
    )
    source_label = escape(_format_config_source_label(config.config_source))
    rate_pct = _format_rate_pct(config.default_commission_rate)
    threshold_usd = _format_usd(config.alert_threshold_usd)
    active_lines = [
        f"Origen resuelto:          [bold cyan]{source_label}[/bold cyan]",
        f"Archivo config.json:      [bold]{cfg_file_txt}[/bold]",
        f"Variables BRANDED_TRACKER_*: {env_txt}",
        (
            f"Tasa comisión por defecto: [bold]{rate_pct}[/bold] "
            f"| Umbral alerta: [bold]{threshold_usd} USD[/bold]"
        ),
        f"Editor por defecto:       [bold]{escape(config.default_editor)}[/bold]",
    ]
    console.print(
        Panel(
            "\n".join(active_lines),
            title="Configuración Activa — branded-tracker",
            border_style="cyan",
        )
    )

    paths_table = Table(title="Rutas Efectivas Resueltas", border_style="blue", show_lines=True)
    paths_table.add_column("Recurso", style="bold cyan", no_wrap=True)
    paths_table.add_column("Ruta Efectiva", overflow="fold")
    paths_table.add_column("Estado en Disco", no_wrap=True)

    paths_table.add_row(
        "excel_path",
        escape(str(config.excel_path)),
        _describe_disk_status(config.excel_path, kind="file"),
    )
    paths_table.add_row(
        "backup_dir",
        escape(str(config.backup_dir)),
        _describe_disk_status(config.backup_dir, kind="dir"),
    )
    paths_table.add_row(
        "reports_dir",
        escape(str(config.reports_dir)),
        _describe_disk_status(config.reports_dir, kind="dir"),
    )
    paths_table.add_row(
        "sync_copy_path",
        escape(str(config.sync_copy_path)) if config.sync_copy_path is not None else "[dim]—[/dim]",
        _describe_disk_status(config.sync_copy_path, kind="sync"),
    )
    console.print(paths_table)

    user_cfg_file = get_user_config_file()
    user_data_dir = get_user_data_dir()
    global_status = (
        "[green]Existe[/green]"
        if user_cfg_file.is_file()
        else "[yellow]No creado[/yellow] (use [cyan]branded config --init[/cyan])"
    )
    console.print(
        Panel(
            f"Config global (user_config_dir): [bold]{escape(str(user_cfg_file))}[/bold] "
            f"[{global_status}]\n"
            f"Datos de usuario (user_data_dir): [bold]{escape(str(user_data_dir))}[/bold]",
            title="Rutas Estándar del Sistema (platformdirs)",
            border_style="magenta",
        )
    )
    return 0


def cmd_config_init(
    *,
    config_arg: str | None,
    excel_path: str | None,
    sync_copy_path: str | None,
    force: bool,
    console: Console,
    prompter: _InteractivePrompter,
) -> int:
    """Initialize global user config.json under user_config_dir with overwrite guard."""
    if config_arg is not None:
        console.print(
            "[bold red]Error de argumentos:[/bold red] --init siempre inicializa la ruta "
            "global del usuario y no puede combinarse con --config."
        )
        console.print(
            "[dim]Ejecute [cyan]branded config --help[/cyan] para ver el uso válido.[/dim]"
        )
        return 2

    if excel_path is not None and not excel_path.strip():
        console.print(
            "[bold red]Error de argumentos:[/bold red] --excel-path no puede estar vacío."
        )
        return 2

    target = get_user_config_file()
    if target.exists() and not force:
        console.print(
            Panel(
                f"Ya existe una configuración global en:\n"
                f"[bold cyan]{escape(str(target))}[/bold cyan]\n\n"
                "Sobrescribirla reemplazará los valores guardados en ese archivo.",
                title="Configuración Global Existente",
                border_style="yellow",
            )
        )
        try:
            confirmed = prompter.ask_confirm(
                "¿Desea sobrescribir la configuración global existente?",
                default=False,
            )
        except EOFError:
            console.print(
                "[bold red]Error de lectura interactiva:[/bold red] No hay entrada disponible "
                "para confirmar la sobrescritura. Use [cyan]branded config --init --force[/cyan]."
            )
            return 1
        if not confirmed:
            console.print(
                "[yellow]Operación cancelada; la configuración global no fue modificada.[/yellow]"
            )
            return 0

    written_path = write_global_config(
        excel_path=excel_path,
        sync_copy_path=sync_copy_path,
    )
    preview = load_app_config_for_source(ConfigSource.USER_GLOBAL, written_path)
    sync_line = (
        escape(str(preview.sync_copy_path))
        if preview.sync_copy_path is not None
        else "Deshabilitado (null)"
    )
    console.print(
        Panel(
            f"Archivo creado/actualizado: [bold green]{escape(str(written_path))}[/bold green]\n"
            f"• excel_path resuelto:     [bold]{escape(str(preview.excel_path))}[/bold]\n"
            f"• backup_dir resuelto:     [bold]{escape(str(preview.backup_dir))}[/bold]\n"
            f"• reports_dir resuelto:    [bold]{escape(str(preview.reports_dir))}[/bold]\n"
            f"• sync_copy_path resuelto: [bold]{sync_line}[/bold]",
            title="Configuración Global Inicializada",
            border_style="green",
        )
    )

    active_env_cfg = os.environ.get(ENV_CONFIG_PATH_VAR, "").strip()
    if active_env_cfg:
        console.print(
            Panel(
                f"La variable de entorno [bold]{ENV_CONFIG_PATH_VAR}[/bold] está definida "
                f"([bold]{escape(active_env_cfg)}[/bold]) y tendrá mayor precedencia "
                "que la configuración global recién creada.",
                title="Aviso de Precedencia Activa",
                border_style="yellow",
            )
        )
    return 0


def cmd_estado(config: AppConfig, console: Console) -> int:
    """Execute read-only 'branded estado' overview."""
    if not config.excel_path.exists():
        console.print(
            Panel(
                f"Aún no existe el archivo {escape(config.excel_path.name)}. "
                "Ejecute [cyan]branded cargar[/cyan] para inicializarlo.",
                title="Estado del Libro",
                border_style="yellow",
            )
        )
        _render_active_paths_footer(config, console)
        return 0

    transactions, cut_rates = load_workbook_state(config.excel_path, config.default_commission_rate)
    summaries = summarize_cuts(transactions, cut_rates)
    conciliation = compute_conciliation(summaries)

    paid_summaries = [s for s in summaries if "(Pagado)" in s.corte]
    pending_cuts = [c for c in cut_rates if not c.pagado]
    if pending_cuts:
        pending_name = pending_cuts[-1].corte
        pending_summary = next(s for s in summaries if s.corte == pending_name)
        last_cut_tx = max(
            (tx.fecha for tx in transactions if tx.corte == pending_name),
            default=None,
        )
        elapsed_days = compute_cut_elapsed_days(
            pending_summary.fecha_inicio,
            pending_summary.fecha_cierre,
            last_tx_date=last_cut_tx,
            reference_date=_current_date(),
        )
        alert_eval = evaluate_threshold_alert(pending_summary, config.alert_threshold_usd)
        _render_progress_and_alerts(
            console,
            alert_eval,
            elapsed_days=elapsed_days,
            previous_paid_summary=paid_summaries[-1] if paid_summaries else None,
        )
    else:
        last_paid_note = ""
        if (
            paid_summaries
            and paid_summaries[-1].fecha_inicio is not None
            and paid_summaries[-1].fecha_cierre is not None
        ):
            last_p = paid_summaries[-1]
            assert last_p.fecha_inicio is not None
            assert last_p.fecha_cierre is not None
            last_paid_note = (
                f"\nÚltimo corte: {last_p.corte} "
                f"({last_p.fecha_inicio.isoformat()} a {last_p.fecha_cierre.isoformat()})."
            )
        console.print(
            Panel(
                f"Todos los cortes registrados se encuentran en estado (Pagado).{last_paid_note}",
                title="Estado de Cortes",
                border_style="green",
            )
        )

    concil_lines = [
        (
            "Producción Neta Acumulada: "
            f"[bold]{conciliation.produccion_neta_acumulada_pts:,} pts[/bold]"
        ),
        f"Retiros Realizados:        [bold]{conciliation.retiros_realizados_pts:,} pts[/bold]",
        (
            f"Saldo Teórico Restante:    [bold cyan]{conciliation.saldo_teorico_pts:,} pts "
            f"({_format_usd(conciliation.saldo_teorico_usd)} USD)[/bold cyan]"
        ),
        (
            f"Bonos Motivacionales Otorgados (informativo): "
            f"{_format_usd(conciliation.bonos_motivacionales_usd)} USD"
        ),
    ]
    console.print(
        Panel(
            "\n".join(concil_lines),
            title="Conciliación de Saldo Teórico en Plataforma",
            border_style="cyan",
        )
    )
    _render_anchor_table(console, transactions)
    _render_active_paths_footer(config, console)
    return 0


def cmd_auditar(
    *,
    saldo_actual: int | None,
    config: AppConfig,
    console: Console,
) -> int:
    """Execute read-only 'branded auditar' validation."""
    if not config.excel_path.exists():
        console.print(f"[bold red]Error:[/bold red] No existe el archivo {config.excel_path}.")
        return 1

    platform_pts: int | None = int(saldo_actual) if saldo_actual is not None else None
    report = audit_workbook(
        config.excel_path,
        config.default_commission_rate,
        platform_balance_pts=platform_pts,
    )

    schema_label = (
        "[green]Migrado (fechas de corte + tasas dinámicas + DAG acíclico)[/green]"
        if report.schema_migrated
        else (
            "[yellow]Requiere migración de esquema "
            "(se actualizará en la próxima escritura)[/yellow]"
        )
    )
    err_label = (
        "[bold green]0 errores[/bold green]"
        if not report.formula_errors
        else f"[bold red]{len(report.formula_errors)} errores[/bold red]"
    )
    unclass_label = (
        "[bold green]0 filas[/bold green]"
        if not report.unclassified_rows
        else (
            f"[bold red]{len(report.unclassified_rows)} filas "
            f"({report.unclassified_rows})[/bold red]"
        )
    )
    theo_usd = Decimal(report.theoretical_balance_pts) / POINTS_PER_USD

    audit_table = Table(
        title=f"Auditoría de Integridad — {config.excel_path.name}",
        border_style="blue",
    )
    audit_table.add_column("Verificación")
    audit_table.add_column("Resultado")
    audit_table.add_row("Esquema del libro", schema_label)
    audit_table.add_row("Integridad de fórmulas y referencias", err_label)
    audit_table.add_row("Filas sin clasificar ('Otro')", unclass_label)
    audit_table.add_row(
        "Tasa de descalificación global",
        (
            f"{report.disqualification_rate_pct}% "
            f"({report.total_disqualified} no calif. / "
            f"{report.total_surveys + report.total_disqualified} intentos)"
        ),
    )
    audit_table.add_row(
        "Saldo teórico en plataforma",
        f"{report.theoretical_balance_pts:,} pts ({_format_usd(theo_usd)} USD)",
    )
    console.print(audit_table)

    if report.formula_errors:
        console.print(
            Panel(
                "\n".join(f"• {err}" for err in report.formula_errors),
                title="Errores Estructurales / Fórmulas",
                border_style="red",
            )
        )

    if report.structural_warnings:
        console.print(
            Panel(
                "\n".join(f"• {warn}" for warn in report.structural_warnings),
                title="Avisos Estructurales",
                border_style="yellow",
            )
        )

    if platform_pts is not None:
        _render_balance_check(console, report.theoretical_balance_pts, platform_pts)

    has_balance_mismatch = report.balance_diff_pts not in (None, 0)
    if report.formula_errors or report.unclassified_rows or has_balance_mismatch:
        return 1
    return 0


def _select_week_interactively(
    console: Console,
    prompter: _InteractivePrompter,
    week_options: Sequence[WeekOption],
) -> str | None:
    """Display available ISO weeks in Rich and return selected YYYY-Www or None on cancel."""
    table = Table(
        title="Semanas ISO Disponibles (Lunes a Domingo)",
        border_style="cyan",
    )
    table.add_column("#", justify="right", style="bold cyan")
    table.add_column("Semana", style="bold")
    table.add_column("Referencia", style="magenta")
    table.add_column("Rango (Lun-Dom)")
    table.add_column("Días act.", justify="right")
    table.add_column("Base Trab.", justify="right", style="bold")
    table.add_column("Equiv. USD", justify="right", style="bold green")

    for opt in week_options:
        table.add_row(
            str(opt.index),
            opt.week_code,
            opt.relative_label,
            opt.range_label,
            str(opt.active_days),
            f"{opt.base_trabajador_pts:,} pts",
            _format_usd(opt.equivalente_usd),
        )
    console.print(table)

    valid_choices = {str(opt.index): opt.week_code for opt in week_options}
    valid_choices["c"] = "Cancelar"
    choice = prompter.ask_choice("Seleccione una semana", valid_choices, default="1")
    if choice == "c":
        console.print("[yellow]Selección de semana cancelada.[/yellow]")
        return None
    return valid_choices[choice]


def cmd_diario(
    *,
    dia: str | None,
    semana: str | None,
    elegir_semana: bool,
    mes: str | None,
    desde: str | None,
    hasta: str | None,
    todo: bool,
    incluir_vacios: bool,
    no_guardar: bool,
    config: AppConfig,
    console: Console,
    prompter: _InteractivePrompter | None = None,
) -> int:
    """Execute read-only 'branded diario' operational daily worker report."""
    try:
        validate_exclusive_date_filters(
            dia=dia,
            semana=semana,
            elegir_semana=elegir_semana,
            mes=mes,
            desde=desde,
            hasta=hasta,
            todo=todo,
        )
    except ValueError as exc:
        console.print(f"[bold red]Filtro inválido:[/bold red] {exc}")
        console.print(
            "[dim]Consulte [cyan]branded diario --help[/cyan] para ver formatos válidos.[/dim]"
        )
        return 2

    if not config.excel_path.exists():
        console.print(
            Panel(
                f"Aún no existe el archivo {config.excel_path.name}. "
                "Ejecute [cyan]branded cargar[/cyan] para inicializarlo.",
                title="Resumen Diario Operativo",
                border_style="yellow",
            )
        )
        return 1

    transactions, cut_rates = load_workbook_state(config.excel_path, config.default_commission_rate)
    today = _current_date()
    effective_semana: str | None = semana

    if elegir_semana:
        week_options = list_available_weeks(transactions, reference_date=today)
        if not week_options:
            console.print(
                Panel(
                    "El libro aún no tiene transacciones registradas para listar semanas ISO.\n"
                    "Ejecute [cyan]branded cargar[/cyan] para registrar movimientos.",
                    title="Resumen Diario Operativo — Sin Registros",
                    border_style="yellow",
                )
            )
            return 0

        active_prompter = prompter if prompter is not None else _InteractivePrompter(console)
        try:
            picked_week = _select_week_interactively(console, active_prompter, week_options)
        except EOFError:
            console.print(
                "[bold red]Error de lectura interactiva:[/bold red] No hay entrada disponible "
                "para el menú de semanas. Use [cyan]--semana 0[/cyan], [cyan]--semana -1[/cyan] "
                "o [cyan]--semana YYYY-Www[/cyan]."
            )
            return 1
        if picked_week is None:
            return 0
        effective_semana = picked_week

    try:
        filter_spec = resolve_date_filter(
            dia=dia,
            semana=effective_semana,
            elegir_semana=False,
            mes=mes,
            desde=desde,
            hasta=hasta,
            todo=todo,
            include_empty_days=incluir_vacios,
            cut_rates=cut_rates,
            reference_date=today,
        )
    except ValueError as exc:
        console.print(f"[bold red]Filtro inválido:[/bold red] {exc}")
        console.print(
            "[dim]Consulte [cyan]branded diario --help[/cyan] para ver formatos válidos.[/dim]"
        )
        return 2

    report = build_worker_daily_report(transactions, filter_spec, reference_date=today)
    render_daily_report(console, report)

    if report.rows:
        if no_guardar:
            console.print(
                "[dim]Vista solo en pantalla (--no-guardar); no se generó archivo .txt.[/dim]"
            )
        else:
            saved_path = save_daily_report_txt(
                report,
                config.reports_dir,
                excel_name=config.excel_path.name,
            )
            console.print(f"[green]Reporte guardado en:[/green] [bold]{saved_path}[/bold]")
    else:
        console.print("[dim]No se generó archivo .txt (0 registros en el periodo).[/dim]")

    return 0


@dataclass(slots=True)
class _CliRuntime:
    """Shared per-invocation runtime state for Typer commands and test injection."""

    console: Console
    prompt_fn: PromptFunc | None = None
    stdin_text: str | None = None
    config_arg: str | None = None
    capture_help_to_console: bool = False


def _get_runtime(ctx: typer.Context) -> _CliRuntime:
    if isinstance(ctx.obj, _CliRuntime):
        return ctx.obj
    runtime = _CliRuntime(console=Console())
    ctx.obj = runtime
    return runtime


def _emit_help(ctx: typer.Context) -> None:
    """Render Typer Rich help respecting injected Console width during tests."""
    runtime = _get_runtime(ctx)
    if not runtime.capture_help_to_console:
        typer.echo(ctx.get_help(), color=ctx.color)
        return

    buf = io.StringIO()
    prev_columns = os.environ.get("COLUMNS")
    prev_max_width = ctx.max_content_width
    os.environ["COLUMNS"] = str(max(80, runtime.console.width + 1))
    ctx.max_content_width = runtime.console.width
    try:
        with contextlib.redirect_stdout(buf):
            typer.echo(ctx.get_help(), color=ctx.color)
    finally:
        ctx.max_content_width = prev_max_width
        if prev_columns is None:
            os.environ.pop("COLUMNS", None)
        else:
            os.environ["COLUMNS"] = prev_columns

    rendered = buf.getvalue()
    if rendered:
        runtime.console.print(Text.from_ansi(rendered), end="")


def _help_callback(ctx: typer.Context, value: bool) -> None:
    if not value or ctx.resilient_parsing:
        return
    _emit_help(ctx)
    raise typer.Exit(code=0)


ConfigFlag = Annotated[
    str | None,
    typer.Option(
        "--config",
        "-c",
        help=(
            "Ruta explícita a config.json (precedencia máxima: --config > "
            "BRANDED_TRACKER_CONFIG > config global > ./config.json > defaults)."
        ),
        rich_help_panel="Opciones Globales",
    ),
]

HelpFlag = Annotated[
    bool,
    typer.Option(
        "--help",
        "-h",
        is_eager=True,
        callback=_help_callback,
        help="Muestra esta ayuda detallada y sale.",
        rich_help_panel="Opciones Globales",
    ),
]


def _resolve_effective_config_arg(ctx: typer.Context, subcommand_config: str | None) -> str | None:
    runtime = _get_runtime(ctx)
    root_config = runtime.config_arg
    if (
        root_config is not None
        and subcommand_config is not None
        and root_config != subcommand_config
    ):
        msg = (
            "No especifique valores distintos para --config antes y después del subcomando "
            f"({root_config!r} vs {subcommand_config!r})."
        )
        raise typer.BadParameter(msg, param_hint="'--config'")
    return subcommand_config if subcommand_config is not None else root_config


def _load_config_or_exit(console: Console, config_arg: str | None) -> AppConfig:
    cfg_path = Path(config_arg) if config_arg is not None else None
    try:
        return load_app_config(cfg_path)
    except (OSError, ValueError) as exc:
        console.print(f"[bold red]Error de configuración:[/bold red] {escape(str(exc))}")
        raise typer.Exit(code=1) from exc


def _exit_if_nonzero(code: int) -> None:
    if code != 0:
        raise typer.Exit(code=code)


app = typer.Typer(
    name="branded",
    help=(
        "[bold cyan]branded-tracker[/bold cyan] — CLI contable local para "
        "[bold]Branded Surveys[/bold].\n\n"
        "Libro [bold].xlsx[/bold] 100% compatible con Google Sheets (sin APIs externas), "
        "deduplicación determinística en 2 capas, protección de tasas (50% / 55%) "
        "y precisión exacta en [bold]Decimal[/bold]."
    ),
    epilog=(
        "[bold]Variables de entorno:[/bold] "
        "[cyan]BRANDED_TRACKER_CONFIG[/cyan] (ruta a config.json) y "
        "[cyan]BRANDED_TRACKER_*[/cyan] (EXCEL_PATH, BACKUP_DIR, REPORTS_DIR, "
        "SYNC_COPY_PATH, DEFAULT_COMMISSION_RATE, ALERT_THRESHOLD_USD, DEFAULT_EDITOR).\n\n"
        "[bold]Ejemplos Prácticos:[/bold]\n"
        "  [cyan]branded config[/cyan]\n"
        "  [cyan]branded config --init[/cyan]\n"
        "  [cyan]uv run branded estado[/cyan]\n"
        "  [cyan]uv run branded cargar --file lote.txt --saldo 1532[/cyan]\n"
        "  [cyan]uv run branded diario --elegir-semana[/cyan]\n"
        "  [cyan]uv run branded diario --semana -1[/cyan]\n"
        "  [cyan]uv run branded corte[/cyan]\n"
        "  [cyan]uv run branded auditar --saldo-actual 1532[/cyan]"
    ),
    rich_markup_mode="rich",
    no_args_is_help=False,
    add_completion=False,
    context_settings={"help_option_names": []},
)


@app.callback(invoke_without_command=True)
def root_callback(
    ctx: typer.Context,
    config: ConfigFlag = None,
    help_: HelpFlag = False,
) -> None:
    """CLI contable local para Branded Surveys."""
    _ = help_
    runtime = _get_runtime(ctx)
    runtime.config_arg = config
    if ctx.invoked_subcommand is None:
        _emit_help(ctx)
        raise typer.Exit(code=0)


@app.command(
    "estado",
    help=(
        "Vista rápida de solo lectura: progreso del corte pendiente hacia $100.00 USD, "
        "fecha de inicio/cierre (días transcurridos), saldo teórico y últimas 3 filas."
    ),
    epilog=(
        "[bold]Ejemplos Prácticos:[/bold]\n"
        "  [cyan]uv run branded estado[/cyan]\n"
        "  [cyan]uv run branded estado --config config.json[/cyan]"
    ),
)
def estado_command(
    ctx: typer.Context,
    config: ConfigFlag = None,
    help_: HelpFlag = False,
) -> None:
    """Execute read-only 'branded estado' command."""
    _ = help_
    runtime = _get_runtime(ctx)
    cfg_arg = _resolve_effective_config_arg(ctx, config)
    app_config = _load_config_or_exit(runtime.console, cfg_arg)
    _exit_if_nonzero(cmd_estado(app_config, runtime.console))


@app.command(
    "cargar",
    help=(
        "Carga y deduplica transacciones en 2 capas desde nano/$EDITOR, archivo o stdin, "
        "con clasificación automática de rechazos (con aviso), gap warning y alertas de meta."
    ),
    epilog=(
        "[bold]Ejemplos Prácticos:[/bold]\n"
        "  [cyan]uv run branded cargar[/cyan]\n"
        "  [cyan]uv run branded cargar --file lote.txt --saldo 1532[/cyan]\n"
        "  [cyan]cat lote.txt | uv run branded cargar --saldo 1532[/cyan]"
    ),
)
def cargar_command(
    ctx: typer.Context,
    file: Annotated[
        str | None,
        typer.Option(
            "--file",
            help="Lee transacciones desde un archivo de texto en lugar de abrir $EDITOR.",
            rich_help_panel="Origen y Conciliación",
        ),
    ] = None,
    saldo: Annotated[
        int | None,
        typer.Option(
            "--saldo",
            min=0,
            help="Saldo visible actual en puntos en Branded Surveys para verificar cuadre.",
            rich_help_panel="Origen y Conciliación",
        ),
    ] = None,
    config: ConfigFlag = None,
    help_: HelpFlag = False,
) -> None:
    """Execute 'branded cargar' command."""
    _ = help_
    runtime = _get_runtime(ctx)
    cfg_arg = _resolve_effective_config_arg(ctx, config)
    app_config = _load_config_or_exit(runtime.console, cfg_arg)
    prompter = _InteractivePrompter(runtime.console, custom_prompt=runtime.prompt_fn)
    try:
        rc = cmd_cargar(
            file=file,
            saldo=saldo,
            config=app_config,
            console=runtime.console,
            prompter=prompter,
            stdin_text=runtime.stdin_text,
        )
    finally:
        prompter.close()
    _exit_if_nonzero(rc)


@app.command(
    "diario",
    help=(
        "Reporte operativo de producción diaria del trabajador (línea continua en corte pendiente; "
        "excluye retiros, bonos y rechazadas sin crédito) en terminal Rich y .txt."
    ),
    epilog=(
        "[bold]Reglas:[/bold] Los filtros [cyan]--dia[/cyan], [cyan]--semana[/cyan], "
        "[cyan]--elegir-semana[/cyan], [cyan]--mes[/cyan], [cyan]--desde/--hasta[/cyan] y "
        "[cyan]--todo[/cyan] son mutuamente excluyentes.\n\n"
        "[bold]Ejemplos Prácticos:[/bold]\n"
        "  [cyan]uv run branded diario[/cyan]\n"
        "  [cyan]uv run branded diario --elegir-semana[/cyan]\n"
        "  [cyan]uv run branded diario --semana -1[/cyan]\n"
        "  [cyan]uv run branded diario --dia ayer[/cyan]\n"
        "  [cyan]uv run branded diario --semana 2026-W49 --incluir-vacios[/cyan]\n"
        "  [cyan]uv run branded diario --mes actual --no-guardar[/cyan]"
    ),
)
def diario_command(
    ctx: typer.Context,
    dia: Annotated[
        str | None,
        typer.Option(
            "--dia",
            help="Fecha específica: YYYY-MM-DD, 'hoy' o 'ayer'.",
            rich_help_panel="Filtros de Fecha (Excluyentes)",
        ),
    ] = None,
    semana: Annotated[
        str | None,
        typer.Option(
            "--semana",
            help="Semana ISO (Lun-Dom): 0, -1, -2..., YYYY-Www, 'actual', 'anterior' o YYYY-MM-DD.",
            rich_help_panel="Filtros de Fecha (Excluyentes)",
        ),
    ] = None,
    elegir_semana: Annotated[
        bool,
        typer.Option(
            "--elegir-semana",
            "-S",
            help="Abre el menú interactivo numerado para elegir una semana ISO.",
            rich_help_panel="Filtros de Fecha (Excluyentes)",
        ),
    ] = False,
    mes: Annotated[
        str | None,
        typer.Option(
            "--mes",
            help="Mes calendario completo: YYYY-MM, 'actual' o 'anterior'.",
            rich_help_panel="Filtros de Fecha (Excluyentes)",
        ),
    ] = None,
    desde: Annotated[
        str | None,
        typer.Option(
            "--desde",
            help="Fecha inicial inclusiva del rango (YYYY-MM-DD, 'hoy' o 'ayer').",
            rich_help_panel="Filtros de Fecha (Excluyentes)",
        ),
    ] = None,
    hasta: Annotated[
        str | None,
        typer.Option(
            "--hasta",
            help="Fecha final inclusiva del rango (YYYY-MM-DD, 'hoy' o 'ayer').",
            rich_help_panel="Filtros de Fecha (Excluyentes)",
        ),
    ] = None,
    todo: Annotated[
        bool,
        typer.Option(
            "--todo",
            help="Muestra todo el historial de base trabajador sin filtrar por corte.",
            rich_help_panel="Filtros de Fecha (Excluyentes)",
        ),
    ] = False,
    incluir_vacios: Annotated[
        bool,
        typer.Option(
            "--incluir-vacios",
            help="Incluye días calendario sin actividad (0 pts) al usar filtros explícitos.",
            rich_help_panel="Formato y Exportación",
        ),
    ] = False,
    no_guardar: Annotated[
        bool,
        typer.Option(
            "--no-guardar",
            help="Muestra el reporte únicamente en pantalla sin generar archivo .txt.",
            rich_help_panel="Formato y Exportación",
        ),
    ] = False,
    config: ConfigFlag = None,
    help_: HelpFlag = False,
) -> None:
    """Execute read-only 'branded diario' command."""
    _ = help_
    runtime = _get_runtime(ctx)
    cfg_arg = _resolve_effective_config_arg(ctx, config)
    app_config = _load_config_or_exit(runtime.console, cfg_arg)
    prompter = _InteractivePrompter(runtime.console, custom_prompt=runtime.prompt_fn)
    try:
        rc = cmd_diario(
            dia=dia,
            semana=semana,
            elegir_semana=elegir_semana,
            mes=mes,
            desde=desde,
            hasta=hasta,
            todo=todo,
            incluir_vacios=incluir_vacios,
            no_guardar=no_guardar,
            config=app_config,
            console=runtime.console,
            prompter=prompter,
        )
    finally:
        prompter.close()
    _exit_if_nonzero(rc)


@app.command(
    "corte",
    help=(
        "Muestra el desglose y periodo del corte pendiente, registra el pago real en USD, "
        "cierra como (Pagado), abre el siguiente corte y sincroniza copia opcional."
    ),
    epilog=(
        "[bold]Ejemplos Prácticos:[/bold]\n"
        "  [cyan]uv run branded corte[/cyan]\n"
        "  [cyan]uv run branded corte --fecha-cierre 2026-12-05[/cyan]\n"
        "  [cyan]uv run branded corte --config config.json[/cyan]"
    ),
)
def corte_command(
    ctx: typer.Context,
    fecha_cierre: Annotated[
        str | None,
        typer.Option(
            "--fecha-cierre",
            help=(
                "Fecha de cierre manual en formato YYYY-MM-DD "
                "(por defecto usa la última transacción del corte)."
            ),
            rich_help_panel="Opciones de Liquidación",
        ),
    ] = None,
    config: ConfigFlag = None,
    help_: HelpFlag = False,
) -> None:
    """Execute 'branded corte' command."""
    _ = help_
    runtime = _get_runtime(ctx)
    cfg_arg = _resolve_effective_config_arg(ctx, config)
    app_config = _load_config_or_exit(runtime.console, cfg_arg)
    prompter = _InteractivePrompter(runtime.console, custom_prompt=runtime.prompt_fn)
    try:
        rc = cmd_corte(
            fecha_cierre=fecha_cierre,
            config=app_config,
            console=runtime.console,
            prompter=prompter,
        )
    finally:
        prompter.close()
    _exit_if_nonzero(rc)


@app.command(
    "auditar",
    help=(
        "Auditoría de solo lectura: valida esquema, fórmulas sin referencias circulares, "
        "filas sin clasificar, tasa de descalificación y cuadre con saldo en plataforma."
    ),
    epilog=(
        "[bold]Ejemplos Prácticos:[/bold]\n"
        "  [cyan]uv run branded auditar[/cyan]\n"
        "  [cyan]uv run branded auditar --saldo-actual 1532[/cyan]"
    ),
)
def auditar_command(
    ctx: typer.Context,
    saldo_actual: Annotated[
        int | None,
        typer.Option(
            "--saldo-actual",
            min=0,
            help="Saldo visible actual en puntos en Branded Surveys para auditar conciliación.",
            rich_help_panel="Conciliación",
        ),
    ] = None,
    config: ConfigFlag = None,
    help_: HelpFlag = False,
) -> None:
    """Execute read-only 'branded auditar' command."""
    _ = help_
    runtime = _get_runtime(ctx)
    cfg_arg = _resolve_effective_config_arg(ctx, config)
    app_config = _load_config_or_exit(runtime.console, cfg_arg)
    _exit_if_nonzero(
        cmd_auditar(
            saldo_actual=saldo_actual,
            config=app_config,
            console=runtime.console,
        )
    )


@app.command(
    "config",
    help=(
        "Inspecciona en solo lectura la configuración y rutas efectivas resueltas, "
        "o inicializa la configuración global estándar con --init."
    ),
    epilog=(
        "[bold]Ejemplos Prácticos:[/bold]\n"
        "  [cyan]branded config[/cyan]\n"
        "  [cyan]branded config --init[/cyan]\n"
        "  [cyan]branded config --init --excel-path ~/Branded/Control.xlsx[/cyan]\n"
        "  [cyan]branded config --init --excel-path Control.xlsx "
        "--sync-copy-path /mnt/chromeos/GoogleDrive/MyDrive/Branded[/cyan]"
    ),
)
def config_command(
    ctx: typer.Context,
    init: Annotated[
        bool,
        typer.Option(
            "--init",
            help="Inicializa config.json en el directorio estándar global de usuario.",
            rich_help_panel="Inicialización Global",
        ),
    ] = False,
    excel_path: Annotated[
        str | None,
        typer.Option(
            "--excel-path",
            help="Ruta personalizada para excel_path al ejecutar --init.",
            rich_help_panel="Inicialización Global",
        ),
    ] = None,
    sync_copy_path: Annotated[
        str | None,
        typer.Option(
            "--sync-copy-path",
            help="Ruta de sincronización externa (ej. Google Drive) o '' al ejecutar --init.",
            rich_help_panel="Inicialización Global",
        ),
    ] = None,
    force: Annotated[
        bool,
        typer.Option(
            "--force",
            help="Sobrescribe la configuración global existente sin pedir confirmación (--init).",
            rich_help_panel="Inicialización Global",
        ),
    ] = False,
    config: ConfigFlag = None,
    help_: HelpFlag = False,
) -> None:
    """Execute 'branded config' command."""
    _ = help_
    runtime = _get_runtime(ctx)
    cfg_arg = _resolve_effective_config_arg(ctx, config)

    if not init and (excel_path is not None or sync_copy_path is not None or force):
        runtime.console.print(
            "[bold red]Error de argumentos:[/bold red] --excel-path, --sync-copy-path y "
            "--force solo pueden usarse junto con --init."
        )
        runtime.console.print(
            "[dim]Ejecute [cyan]branded config --help[/cyan] para ver el uso válido.[/dim]"
        )
        raise typer.Exit(code=2)

    if init:
        prompter_init = _InteractivePrompter(runtime.console, custom_prompt=runtime.prompt_fn)
        try:
            rc = cmd_config_init(
                config_arg=cfg_arg,
                excel_path=excel_path,
                sync_copy_path=sync_copy_path,
                force=force,
                console=runtime.console,
                prompter=prompter_init,
            )
        except (OSError, ValueError) as exc:
            runtime.console.print(
                f"[bold red]Error de configuración:[/bold red] {escape(str(exc))}"
            )
            raise typer.Exit(code=1) from exc
        finally:
            prompter_init.close()
        _exit_if_nonzero(rc)
        return

    app_config = _load_config_or_exit(runtime.console, cfg_arg)
    _exit_if_nonzero(cmd_config_show(app_config, runtime.console))


def main(
    argv: Sequence[str] | None = None,
    *,
    console: Console | None = None,
    prompt_fn: PromptFunc | None = None,
    stdin_text: str | None = None,
) -> int:
    """CLI entry point returning POSIX exit code."""
    active_console = console if console is not None else Console()
    runtime = _CliRuntime(
        console=active_console,
        prompt_fn=prompt_fn,
        stdin_text=stdin_text,
        capture_help_to_console=console is not None,
    )
    click_command = typer.main.get_command(app)
    try:
        result: object = click_command.main(
            args=list(argv) if argv is not None else None,
            prog_name="branded",
            standalone_mode=False,
            obj=runtime,
        )
        return result if isinstance(result, int) else 0
    except typer.Exit as exc:
        return int(exc.exit_code)
    except typer.TyperException as exc:
        raw_exit: object = getattr(exc, "exit_code", 1)
        exit_code = raw_exit if isinstance(raw_exit, int) else 1
        format_fn: object = getattr(exc, "format_message", None)
        message = str(format_fn()) if callable(format_fn) else str(exc)
        if exit_code == 2:
            active_console.print(f"[bold red]Error de argumentos:[/bold red] {escape(message)}")
            raw_ctx: object = getattr(exc, "ctx", None)
            raw_cmd_path: object = getattr(raw_ctx, "command_path", None)
            cmd_path = raw_cmd_path if isinstance(raw_cmd_path, str) else "branded"
            active_console.print(
                f"[dim]Ejecute [cyan]{escape(cmd_path)} --help[/cyan] "
                "para ver opciones y ejemplos.[/dim]"
            )
        else:
            active_console.print(f"[bold red]Error:[/bold red] {escape(message)}")
        return exit_code
    except (KeyboardInterrupt, typer.Abort):
        active_console.print("\n[yellow]Operación interrumpida por el usuario.[/yellow]")
        return 130
    except SystemExit as exc:
        if isinstance(exc.code, int):
            return exc.code
        return 0 if exc.code is None else 1


if __name__ == "__main__":
    raise SystemExit(main())
