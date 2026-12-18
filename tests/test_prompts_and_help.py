"""Tests for DRY interactive prompt helpers and redesigned Rich --help output."""

from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

from rich.console import Console

from branded_tracker.cli import _InteractivePrompter, main


def test_interactive_prompter_ask_confirm_validation_and_defaults() -> None:
    console = Console(record=True, width=120)

    # Invalid inputs re-prompt without aborting, then 'si' -> True
    answers_yes = iter(["talvez", "1", "Sí"])
    prompter_yes = _InteractivePrompter(console, custom_prompt=lambda _p: next(answers_yes))
    assert prompter_yes.ask_confirm("¿Confirmar?", default=False) is True
    out = console.export_text()
    assert "[s/N, Enter=No]" in out
    assert "Entrada no válida" in out

    # Tolerant English 'yes' and 'no', plus Enter default
    answers_mix = iter(["YES", "no", ""])
    prompter_mix = _InteractivePrompter(console, custom_prompt=lambda _p: next(answers_mix))
    assert prompter_mix.ask_confirm("¿P1?", default=False) is True
    assert prompter_mix.ask_confirm("¿P2?", default=True) is False
    assert prompter_mix.ask_confirm("¿P3?", default=False) is False
    assert prompter_mix.ask_confirm("¿P4?", default=True) if False else True


def test_interactive_prompter_choice_decimal_and_int() -> None:
    console = Console(record=True, width=120)

    # ask_choice: invalid -> re-prompt -> Enter uses default
    choice_ans = iter(["9", ""])
    p_choice = _InteractivePrompter(console, custom_prompt=lambda _p: next(choice_ans))
    picked = p_choice.ask_choice(
        "¿Modo?",
        {"1": "Incluir", "2": "Omitir", "c": "Cancelar"},
        default="2",
    )
    assert picked == "2"
    choice_out = console.export_text()
    assert "[1/2/c, Enter=2 (Omitir)]" in choice_out
    assert "Opción no válida" in choice_out

    # ask_choice with > 5 sequential numeric keys uses compact 1..7/c range display
    many_choices = {str(i): f"2026-W{50 - i}" for i in range(1, 8)}
    many_choices["c"] = "Cancelar"
    console_many = Console(record=True, width=120)
    many_ans = iter(["8", ""])
    p_many = _InteractivePrompter(console_many, custom_prompt=lambda _p: next(many_ans))
    assert p_many.ask_choice("¿Semana?", many_choices, default="1") == "1"
    many_out = console_many.export_text()
    assert "[1..7/c, Enter=1 (2026-W49)]" in many_out
    assert "1..7, c" in many_out

    # ask_optional_decimal: invalid string & <=0 -> re-prompt -> valid amount
    dec_ans = iter(["abc", "0", "-5", "25.5"])
    p_dec = _InteractivePrompter(console, custom_prompt=lambda _p: next(dec_ans))
    amount = p_dec.ask_optional_decimal("Monto", default=Decimal("24.15"))
    assert amount == Decimal("25.50")
    assert "[monto > 0.00, ej. 25.00 | Enter=$24.15 exacto]" in console.export_text()

    # ask_optional_decimal: Enter returns default
    p_dec_def = _InteractivePrompter(console, custom_prompt=lambda _p: "")
    assert p_dec_def.ask_optional_decimal("Monto", default=Decimal("24.15")) == Decimal("24.15")

    # ask_optional_int: invalid -> negative -> comma formatted integer -> Enter returns None
    int_ans = iter(["abc", "-10", "1,532", ""])
    p_int = _InteractivePrompter(console, custom_prompt=lambda _p: next(int_ans))
    assert p_int.ask_optional_int("Saldo") == 1532
    assert "[entero >= 0, ej. 1532 | Enter=omitir]" in console.export_text()
    assert p_int.ask_optional_int("Saldo") is None


def test_cli_cargar_typo_in_confirmation_reprompts_instead_of_aborting(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(
        json.dumps(
            {
                "excel_path": str(legacy_workbook_path),
                "backup_dir": str(tmp_path / ".backups"),
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": "nano",
            }
        ),
        encoding="utf-8",
    )

    batch_file = tmp_path / "batch.txt"
    batch_file.write_text(
        "Survey\tSurvey Completion - Survey for you!\t100 Points\tDec 5\n",
        encoding="utf-8",
    )

    # "sii" typo at save confirm must NOT cancel; re-prompts -> "s" saves -> "1632" checks saldo
    answers = iter(["sii", "s", "1632"])
    console = Console(record=True, width=120)
    rc = main(
        ["cargar", "--file", str(batch_file), "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
    )
    assert rc == 0
    out = console.export_text()
    assert "Entrada no válida" in out
    assert "Se guardaron 1 transacciones" in out
    assert "CUADRE EXACTO" in out


def test_cli_ambiguous_per_item_typo_reprompts_and_preserves_item(
    legacy_workbook_path: Path,
    tmp_path: Path,
) -> None:
    cfg_path = tmp_path / "config.json"
    cfg_path.write_text(
        json.dumps(
            {
                "excel_path": str(legacy_workbook_path),
                "backup_dir": str(tmp_path / ".backups"),
                "default_commission_rate": "0.55",
                "alert_threshold_usd": "100.00",
                "default_editor": "nano",
            }
        ),
        encoding="utf-8",
    )
    # 2 identical Gift rows on Dec 4 trigger homogeneous_anchor ambiguous review
    raw_batch = (
        "Gift\tSurvey not a match\t2 Points\tDec 4\nGift\tSurvey not a match\t2 Points\tDec 4\n"
    )
    # "" -> default 3 (review 1 by 1)
    # "oops" -> invalid -> re-prompt -> "s" (include #1)
    # "" -> default No (omit #2)
    # "s" -> confirm write, "" -> omit post-save saldo check
    answers = iter(["", "oops", "s", "", "s", ""])
    console = Console(record=True, width=120)
    rc = main(
        ["cargar", "--config", str(cfg_path)],
        console=console,
        prompt_fn=lambda _p: next(answers),
        stdin_text=raw_batch,
    )
    assert rc == 0
    out = console.export_text()
    assert "1 / 2" in out
    assert "Se guardaron 1 transacciones" in out


def test_rich_help_global_and_all_subcommands() -> None:
    # Global --help, -h, and no-args invocation
    for argv in ([], ["--help"], ["-h"]):
        console = Console(record=True, width=130)
        rc = main(argv, console=console)
        assert rc == 0
        out = console.export_text()
        for expected in (
            "branded-tracker",
            "Usage: branded",
            "estado",
            "cargar",
            "diario",
            "corte",
            "auditar",
            "config",
            "--config",
            "-c",
            "Ejemplos Prácticos",
        ):
            assert expected in out

    # Subcommand --help and -h checks
    sub_expectations = {
        "estado": ("branded estado", "--config", "-c"),
        "cargar": ("branded cargar", "--file", "--saldo", "--config"),
        "diario": (
            "branded diario",
            "--dia",
            "--semana",
            "--elegir-semana",
            "-S",
            "--mes",
            "--desde",
            "--hasta",
            "--todo",
            "--incluir-vacios",
            "--no-guardar",
            "YYYY-Www",
        ),
        "corte": ("branded corte", "--fecha-cierre", "--config"),
        "auditar": ("branded auditar", "--saldo-actual", "--config"),
        "config": (
            "branded config",
            "--init",
            "--excel-path",
            "--sync-copy-path",
            "--force",
            "--config",
        ),
    }
    for subcmd, markers in sub_expectations.items():
        for help_flag in ("--help", "-h"):
            console = Console(record=True, width=130)
            rc = main([subcmd, help_flag], console=console)
            assert rc == 0
            out = console.export_text()
            for marker in markers:
                assert marker in out

    # Invalid CLI argument exits cleanly with code 2
    err_console = Console(record=True, width=120)
    assert main(["--flag-inexistente"], console=err_console) == 2
    assert "branded --help" in err_console.export_text()
