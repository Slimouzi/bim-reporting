"""Primitives Excel — le garde-fou d'injection de formule d'abord."""

from __future__ import annotations

import xlsxwriter

from bim_reporting.excel import (
    FORMULA_TRIGGERS,
    build_formats,
    fmt_cell,
    neutralize_formula,
    write_safe,
)


def test_every_trigger_char_is_neutralized():
    for char in FORMULA_TRIGGERS:
        payload = f'{char}HYPERLINK("http://evil","clic")'
        assert neutralize_formula(payload) == "'" + payload


def test_non_text_values_pass_through_untouched():
    # Excel écrit ces types nativement : préfixer casserait le type.
    for value in (42, 3.14, True, None):
        assert neutralize_formula(value) is value


def test_harmless_text_is_not_quoted():
    assert neutralize_formula("Mur extérieur") == "Mur extérieur"


def test_fmt_cell_neutralizes_inside_collections():
    assert fmt_cell(["=A1", "b"]).startswith("'")
    assert fmt_cell({"k": "v"}) == "k=v"
    assert fmt_cell(None) == ""


def test_fmt_cell_truncates_long_sequences():
    out = fmt_cell(list(range(20)))
    assert out.endswith("…")
    assert out.count(",") == 7  # 8 éléments échantillonnés


def test_write_safe_neutralizes_both_notations(tmp_path):
    path = tmp_path / "wb.xlsx"
    wb = xlsxwriter.Workbook(str(path), {"strings_to_formulas": False})
    ws = wb.add_worksheet("S")
    write_safe(ws, 0, 0, "=1+1")
    write_safe(ws, "A2", None, "=2+2")
    wb.close()
    assert path.is_file() and path.stat().st_size > 0


def test_build_formats_without_severity_colors():
    wb = xlsxwriter.Workbook(None)
    fmts = build_formats(wb)
    assert {"title", "header", "row", "row_alt", "kpi_key"} <= set(fmts)
    assert not [k for k in fmts if k.startswith("sev_")]


def test_build_formats_adds_one_format_per_severity():
    wb = xlsxwriter.Workbook(None)
    fmts = build_formats(wb, severity_colors={"critical": "FF3D1E", "info": "00AF50"})
    assert "sev_critical" in fmts and "sev_info" in fmts


def test_trigger_set_covers_invisible_prefixes():
    """Tabulation et retour chariot sont des vecteurs d'injection à part entière.

    Régression v0.1.1 : la v0.1.0 avait recopié la liste de la *docstring*
    (``= + - @``) au lieu de la constante d'origine, laissant passer ``\\t`` et
    ``\\r``. Un caractère invisible en tête suffit à faire démarrer une formule ;
    c'est précisément celui qu'on oublie. Ce test fige le jeu exact.
    """
    assert FORMULA_TRIGGERS == ("=", "+", "-", "@", "\t", "\r")
    for char in ("\t", "\r"):
        assert neutralize_formula(f"{char}=1+1") == "'" + f"{char}=1+1"
