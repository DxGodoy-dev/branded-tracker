"""Structured Rich help rendering for 'branded --help' and subcommands."""

from __future__ import annotations

from dataclasses import dataclass

from rich.console import Console
from rich.markup import escape
from rich.panel import Panel
from rich.table import Table


@dataclass(frozen=True, slots=True)
class _FlagHelp:
    flag: str
    fmt: str
    default: str
    description: str


@dataclass(frozen=True, slots=True)
class _CommandHelpSpec:
    name: str
    summary: str
    usage: str
    main_flags_summary: str
    flags: tuple[_FlagHelp, ...]
    examples: tuple[str, ...]


_GLOBAL_CONFIG_FLAG = _FlagHelp(
    flag="--config <RUTA>",
    fmt="Ruta archivo JSON",
    default="Precedencia automática (4 niveles)",
    description=(
        "Ruta explícita a config.json. Si se omite: BRANDED_TRACKER_CONFIG > "
        "global de usuario > ./config.json local > defaults en user_data_dir."
    ),
)

_GLOBAL_HELP_FLAG = _FlagHelp(
    flag="-h, --help",
    fmt="Booleano",
    default="—",
    description="Muestra esta ayuda detallada y sale con código 0.",
)

_COMMAND_SPECS: dict[str, _CommandHelpSpec] = {
    "estado": _CommandHelpSpec(
        name="estado",
        summary=(
            "Vista rápida de solo lectura: progreso del corte pendiente hacia $100.00 USD, "
            "fecha de inicio/cierre (días transcurridos), saldo teórico y últimas 3 filas."
        ),
        usage="branded estado [--config <RUTA>] [-h]",
        main_flags_summary="--config <RUTA>",
        flags=(_GLOBAL_CONFIG_FLAG, _GLOBAL_HELP_FLAG),
        examples=(
            "uv run branded estado",
            "uv run branded estado --config config.json",
        ),
    ),
    "cargar": _CommandHelpSpec(
        name="cargar",
        summary=(
            "Carga y deduplica transacciones en 2 capas desde nano/$EDITOR, archivo o stdin, "
            "con clasificación automática de rechazos (con aviso), alerta de salto de días "
            "y alertas de meta."
        ),
        usage="branded cargar [--file <RUTA>] [--saldo <PTS>] [--config <RUTA>] [-h]",
        main_flags_summary="--file <RUTA>, --saldo <PTS>",
        flags=(
            _FlagHelp(
                flag="--file <RUTA>",
                fmt="Ruta archivo .txt",
                default="Abre $EDITOR / nano",
                description=(
                    "Lee transacciones copiadas desde archivo en lugar de abrir el editor."
                ),
            ),
            _FlagHelp(
                flag="--saldo <PTS>",
                fmt="Entero >= 0 (pts)",
                default="Pregunta opcional",
                description=(
                    "Saldo visible en Branded Surveys para verificar cuadre exacto tras guardar."
                ),
            ),
            _GLOBAL_CONFIG_FLAG,
            _GLOBAL_HELP_FLAG,
        ),
        examples=(
            "uv run branded cargar",
            "uv run branded cargar --file lote.txt --saldo 1532",
            "cat lote.txt | uv run branded cargar --saldo 1532",
        ),
    ),
    "diario": _CommandHelpSpec(
        name="diario",
        summary=(
            "Reporte operativo de producción diaria del trabajador (línea de tiempo continua en "
            "el corte pendiente; excluye retiros, bonos y rechazadas sin crédito) en Rich y .txt."
        ),
        usage=(
            "branded diario [--dia <VAL> | --semana [VAL] | --mes <VAL> | "
            "--desde <VAL> --hasta <VAL> | --todo] [--incluir-vacios] [--no-guardar] "
            "[--config <RUTA>] [-h]"
        ),
        main_flags_summary=(
            "--dia, --semana, --mes, --desde/--hasta, --todo, --incluir-vacios, --no-guardar"
        ),
        flags=(
            _FlagHelp(
                flag="--dia <VAL>",
                fmt="YYYY-MM-DD | hoy | ayer",
                default="Corte pendiente activo",
                description="Filtra exactamente una fecha calendario.",
            ),
            _FlagHelp(
                flag="--semana [VAL]",
                fmt="(vacío) | 0 | -1..-N | YYYY-Www | actual | anterior | YYYY-MM-DD",
                default="Corte pendiente activo",
                description=(
                    "Filtra semana ISO-8601 completa (Lunes a Domingo). Sin valor abre menú "
                    "interactivo numerado; acepta índice relativo (0=actual, -1=pasada, -2...), "
                    "código YYYY-Www o fecha YYYY-MM-DD."
                ),
            ),
            _FlagHelp(
                flag="--mes <VAL>",
                fmt="YYYY-MM | actual | anterior",
                default="Corte pendiente activo",
                description="Filtra el mes calendario completo (día 01 al último día del mes).",
            ),
            _FlagHelp(
                flag="--desde <VAL>",
                fmt="YYYY-MM-DD | hoy | ayer",
                default="Sin cota inferior",
                description="Fecha inicial inclusiva del rango personalizado.",
            ),
            _FlagHelp(
                flag="--hasta <VAL>",
                fmt="YYYY-MM-DD | hoy | ayer",
                default="Sin cota superior",
                description="Fecha final inclusiva del rango personalizado.",
            ),
            _FlagHelp(
                flag="--todo",
                fmt="Booleano",
                default="False",
                description="Muestra todo el historial de base trabajador sin filtrar por corte.",
            ),
            _FlagHelp(
                flag="--incluir-vacios",
                fmt="Booleano",
                default="False",
                description=(
                    "Incluye días calendario sin actividad (0 pts) al usar filtros explícitos "
                    "(--dia, --semana, --mes, --desde/--hasta, --todo)."
                ),
            ),
            _FlagHelp(
                flag="--no-guardar",
                fmt="Booleano",
                default="False (guarda .txt)",
                description=("Muestra el reporte únicamente en pantalla sin generar archivo .txt."),
            ),
            _GLOBAL_CONFIG_FLAG,
            _GLOBAL_HELP_FLAG,
        ),
        examples=(
            "uv run branded diario",
            "uv run branded diario --semana",
            "uv run branded diario --semana -1",
            "uv run branded diario --dia ayer",
            "uv run branded diario --semana 2026-W49 --incluir-vacios",
            "uv run branded diario --mes actual --no-guardar",
            "uv run branded diario --desde 2026-11-26 --hasta 2026-12-04",
        ),
    ),
    "corte": _CommandHelpSpec(
        name="corte",
        summary=(
            "Muestra el desglose y periodo (Inicio / Cierre proyectado) del corte pendiente, "
            "registra el pago real en USD, cierra como (Pagado), abre el siguiente corte y "
            "sincroniza copia si sync_copy_path está configurado."
        ),
        usage="branded corte [--fecha-cierre <YYYY-MM-DD>] [--config <RUTA>] [-h]",
        main_flags_summary="--fecha-cierre <YYYY-MM-DD>, --config <RUTA>",
        flags=(
            _FlagHelp(
                flag="--fecha-cierre <FECHA>",
                fmt="YYYY-MM-DD",
                default="Última tx del corte",
                description=(
                    "Anula manualmente la fecha de cierre proyectada "
                    "(debe ser >= inicio y >= última transacción del corte)."
                ),
            ),
            _GLOBAL_CONFIG_FLAG,
            _GLOBAL_HELP_FLAG,
        ),
        examples=(
            "uv run branded corte",
            "uv run branded corte --fecha-cierre 2026-12-05",
            "uv run branded corte --config config.json",
        ),
    ),
    "auditar": _CommandHelpSpec(
        name="auditar",
        summary=(
            "Auditoría de solo lectura: valida esquema, fórmulas sin referencias circulares, "
            "filas sin clasificar, tasa de descalificación y cuadre con saldo en plataforma."
        ),
        usage="branded auditar [--saldo-actual <PTS>] [--config <RUTA>] [-h]",
        main_flags_summary="--saldo-actual <PTS>",
        flags=(
            _FlagHelp(
                flag="--saldo-actual <PTS>",
                fmt="Entero >= 0 (pts)",
                default="Omitido (no cuadra)",
                description=(
                    "Saldo visible en Branded Surveys para auditar diferencia exacta vs teórico."
                ),
            ),
            _GLOBAL_CONFIG_FLAG,
            _GLOBAL_HELP_FLAG,
        ),
        examples=(
            "uv run branded auditar",
            "uv run branded auditar --saldo-actual 1532",
        ),
    ),
    "config": _CommandHelpSpec(
        name="config",
        summary=(
            "Inspecciona en solo lectura la configuración y rutas efectivas resueltas, "
            "o inicializa la configuración global estándar con --init."
        ),
        usage=(
            "branded config [--init [--excel-path <RUTA>] [--sync-copy-path <RUTA>] "
            "[--force]] [--config <RUTA>] [-h]"
        ),
        main_flags_summary="--init, --excel-path <RUTA>, --sync-copy-path <RUTA>, --force",
        flags=(
            _FlagHelp(
                flag="--init",
                fmt="Booleano",
                default="False (solo lectura)",
                description=(
                    "Crea config.json en el directorio global estándar de usuario "
                    "(con confirmación si ya existe)."
                ),
            ),
            _FlagHelp(
                flag="--excel-path <RUTA>",
                fmt="Ruta .xlsx (con --init)",
                default="Control_Ganancias_Branded_Surveys.xlsx",
                description=(
                    "Preconfigura excel_path en el config.json global al ejecutar --init."
                ),
            ),
            _FlagHelp(
                flag="--sync-copy-path <RUTA>",
                fmt="Ruta o '' (con --init)",
                default="null (deshabilitado)",
                description=(
                    "Preconfigura sync_copy_path (ej. carpeta Google Drive) al ejecutar --init."
                ),
            ),
            _FlagHelp(
                flag="--force",
                fmt="Booleano (con --init)",
                default="False (pide [s/N])",
                description=(
                    "Sobrescribe el config.json global existente sin solicitar confirmación."
                ),
            ),
            _GLOBAL_CONFIG_FLAG,
            _GLOBAL_HELP_FLAG,
        ),
        examples=(
            "branded config",
            "branded config --init",
            "branded config --init --excel-path ~/Branded/Control.xlsx",
            (
                "branded config --init --excel-path Control.xlsx "
                "--sync-copy-path /mnt/chromeos/GoogleDrive/MyDrive/Branded"
            ),
        ),
    ),
}

_COMMAND_ORDER: tuple[str, ...] = ("estado", "cargar", "diario", "corte", "auditar", "config")


def render_main_help(console: Console) -> None:
    """Render structured Rich global help for 'branded --help'."""
    header_body = (
        "[bold cyan]branded-tracker[/bold cyan] — CLI contable local para "
        "[bold]Branded Surveys[/bold]\n\n"
        "• Libro [bold].xlsx[/bold] 100% compatible con Google Sheets (sin APIs externas).\n"
        "• Deduplicación determinística en 2 capas, protección de tasas (50% / 55%) "
        "y precisión exacta en [bold]Decimal[/bold].\n\n"
        "[bold]Uso:[/bold] [cyan]branded <subcomando> \\[opciones][/cyan]"
    )
    console.print(
        Panel(
            header_body,
            title="Ayuda General — branded-tracker",
            border_style="cyan",
        )
    )

    cmd_table = Table(
        title="Subcomandos Disponibles",
        border_style="blue",
        show_lines=True,
    )
    cmd_table.add_column("Subcomando", style="bold cyan", no_wrap=True)
    cmd_table.add_column("Propósito Operativo")
    cmd_table.add_column("Opciones Principales", style="green")

    for cmd_name in _COMMAND_ORDER:
        spec = _COMMAND_SPECS[cmd_name]
        cmd_table.add_row(spec.name, spec.summary, spec.main_flags_summary)
    console.print(cmd_table)

    console.print(
        Panel(
            "• [bold]--config <RUTA>[/bold]           Ruta explícita a config.json "
            "(prioridad máxima, disponible en todos los subcomandos).\n"
            "• [bold]BRANDED_TRACKER_CONFIG[/bold]    Variable de entorno con ruta alternativa "
            "a config.json (nivel 2).\n"
            "• [bold]BRANDED_TRACKER_*[/bold]         Sobrescribe campos individuales "
            "(EXCEL_PATH, BACKUP_DIR, REPORTS_DIR, SYNC_COPY_PATH, etc.).\n"
            "• [bold]-h, --help[/bold]                Muestra ayuda general o detallada de un "
            "subcomando ([cyan]branded <cmd> --help[/cyan]).",
            title="Opciones Globales y Variables de Entorno",
            border_style="magenta",
        )
    )

    examples_lines = [
        "branded config",
        "branded config --init",
        "uv run branded estado",
        "uv run branded cargar --file lote.txt --saldo 1532",
        "uv run branded diario --semana",
        "uv run branded diario --semana -1",
        "uv run branded diario --mes 2026-12 --no-guardar",
        "uv run branded corte",
        "uv run branded auditar --saldo-actual 1532",
    ]
    console.print(
        Panel(
            "\n".join(f"  [cyan]{ex}[/cyan]" for ex in examples_lines),
            title="Ejemplos Prácticos Listos para Ejecutar",
            border_style="green",
        )
    )


def render_subcommand_help(console: Console, command: str) -> None:
    """Render detailed Rich help for a specific subcommand."""
    spec = _COMMAND_SPECS.get(command)
    if spec is None:
        render_main_help(console)
        return

    console.print(
        Panel(
            f"[bold]Uso:[/bold] [cyan]{escape(spec.usage)}[/cyan]\n\n{spec.summary}",
            title=f"Ayuda del Subcomando: branded {spec.name}",
            border_style="cyan",
        )
    )

    flags_table = Table(
        title=f"Opciones y Flags — branded {spec.name}",
        border_style="blue",
        show_lines=True,
    )
    flags_table.add_column("Flag", style="bold cyan", no_wrap=True)
    flags_table.add_column("Formato / Valores", style="yellow")
    flags_table.add_column("Por defecto", style="magenta")
    flags_table.add_column("Descripción")

    for flag in spec.flags:
        flags_table.add_row(
            escape(flag.flag),
            escape(flag.fmt),
            escape(flag.default),
            escape(flag.description),
        )
    console.print(flags_table)

    if spec.name == "cargar":
        console.print(
            Panel(
                "• [bold]Protección de libro faltante/vacío:[/bold] Si el .xlsx configurado no "
                "existe o tiene 0 transacciones, solicita confirmación explícita antes de abrir "
                "el editor o leer entrada.\n"
                "• [bold]Clasificación automática de rechazos:[/bold] Resuelve 1 a 1 "
                "[bold]Rejected (Reversión)[/bold] vs [bold]Rejected (Sin crédito)[/bold] con "
                "guarda anti doble-reversión y muestra un resumen antes de guardar.\n"
                "• [bold]Aviso de salto de días (Gap Warning):[/bold] Alerta (sin bloquear) "
                "cuando faltan días calendario entre la cola del Excel y el nuevo lote sin "
                "ancla contigua.\n"
                "• [bold]Sincronización automática opcional:[/bold] Si [bold]sync_copy_path[/bold] "
                "está definido en config.json, copia el .xlsx tras guardar (aviso no bloqueante "
                "si el destino no está montado).",
                title="Guardas Operativas — branded cargar",
                border_style="yellow",
            )
        )

    if spec.name == "diario":
        console.print(
            Panel(
                "• Los filtros [bold]--dia[/bold], [bold]--semana[/bold], [bold]--mes[/bold], "
                "[bold]--desde/--hasta[/bold] y [bold]--todo[/bold] son mutuamente excluyentes.\n"
                "• [bold]--semana[/bold] sin valor abre un menú interactivo numerado de semanas "
                "disponibles; también acepta índices relativos ([bold]0[/bold], [bold]-1[/bold], "
                "[bold]-2[/bold]...), [bold]YYYY-Www[/bold] o fechas [bold]YYYY-MM-DD[/bold].\n"
                "• Sin filtros, muestra una línea de tiempo [bold]continua día a día[/bold] desde "
                "la Fecha Inicio del [bold]corte (Pendiente) activo[/bold] hasta hoy "
                "(marcando con [bold](-)[/bold] los días sin actividad base trabajador).\n"
                "• Con filtros explícitos, muestra solo días con actividad salvo que se indique "
                "[bold]--incluir-vacios[/bold].\n"
                "• Por defecto exporta automáticamente un [bold].txt[/bold] sin secuencias ANSI "
                "en [bold]reports_dir[/bold] (salvo [bold]--no-guardar[/bold] o 0 filas).",
                title="Reglas de Filtrado y Exportación",
                border_style="yellow",
            )
        )

    if spec.name == "config":
        console.print(
            Panel(
                "• [bold]Precedencia de archivo (4 niveles):[/bold] [cyan]--config[/cyan] > "
                "[cyan]BRANDED_TRACKER_CONFIG[/cyan] > config global ([bold]platformdirs[/bold]) "
                "> [bold]./config.json[/bold] local > valores por defecto.\n"
                "• [bold]Anclaje de rutas relativas:[/bold] En config global o defaults, las "
                "rutas relativas se anclan a [bold]user_data_dir[/bold] (nunca dentro de "
                "~/.config ni dependiendo del cwd). Con --config, BRANDED_TRACKER_CONFIG o "
                "./config.json local, se anclan al directorio del config.json activo.\n"
                "• [bold]Sobrescritura por entorno:[/bold] Las variables "
                "[cyan]BRANDED_TRACKER_EXCEL_PATH[/cyan], [cyan]BRANDED_TRACKER_BACKUP_DIR[/cyan], "
                "[cyan]BRANDED_TRACKER_REPORTS_DIR[/cyan], "
                "[cyan]BRANDED_TRACKER_SYNC_COPY_PATH[/cyan], "
                "[cyan]BRANDED_TRACKER_DEFAULT_COMMISSION_RATE[/cyan], "
                "[cyan]BRANDED_TRACKER_ALERT_THRESHOLD_USD[/cyan] y "
                "[cyan]BRANDED_TRACKER_DEFAULT_EDITOR[/cyan] prevalecen sobre el JSON activo.",
                title="Precedencia y Anclaje de Rutas — branded config",
                border_style="yellow",
            )
        )

    console.print(
        Panel(
            "\n".join(f"  [cyan]{ex}[/cyan]" for ex in spec.examples),
            title=f"Ejemplos — branded {spec.name}",
            border_style="green",
        )
    )
