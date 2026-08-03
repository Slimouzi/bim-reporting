"""Primitives Word : rendu valide, et paramètres éditoriaux bien externalisés."""

from __future__ import annotations

import pytest
from docx import Document
from docx.shared import RGBColor

from bim_reporting.theming import BIMDATA_PRIMARY
from bim_reporting.word import (
    add_heading,
    hex_to_rgb,
    kpi_table,
    kv_or_na,
    model_meta,
    para_intro,
    render_with_source,
    section_break,
    shade_cell,
)

NA = "Information non disponible dans les documents fournis."


def test_hex_to_rgb_matches_docx_color():
    assert hex_to_rgb(BIMDATA_PRIMARY) == RGBColor(0x2F, 0x37, 0x4A)


def test_add_heading_level1_adds_accent_rule():
    doc = Document()
    before = len(doc.paragraphs)
    add_heading(doc, "Titre", level=1)
    # Le H1 ajoute le titre + le filet d'accent jaune.
    assert len(doc.paragraphs) == before + 2


def test_add_heading_level2_has_no_accent_rule():
    doc = Document()
    before = len(doc.paragraphs)
    add_heading(doc, "Sous-titre", level=2)
    assert len(doc.paragraphs) == before + 1


def test_section_break_on_empty_document_does_not_raise():
    doc = Document()
    section_break(doc)  # branche `add_page_break`
    add_heading(doc, "T", level=2)
    section_break(doc)  # branche « attacher au dernier paragraphe »


def test_kpi_table_shades_label_column():
    doc = Document()
    kpi_table(doc, [("Éléments", "1 024"), ("Anomalies", "12")])
    table = doc.tables[0]
    assert len(table.rows) == 2
    assert table.rows[0].cells[0].text == "Éléments"
    assert table.rows[0].cells[1].text == "1 024"


def test_shade_cell_writes_fill_attribute():
    doc = Document()
    cell = doc.add_table(rows=1, cols=1).rows[0].cells[0]
    shade_cell(cell, "F0F5FF")
    assert "F0F5FF" in cell._tc.xml


def test_render_with_source_traceability_suffixes():
    assert render_with_source("Val", "user") == "Val"
    assert render_with_source("Val", "extracted").endswith("à confirmer)")
    assert render_with_source("Val", "deduced").endswith("à confirmer)")
    assert render_with_source("", "extracted") == ""


def test_render_with_source_suffixes_are_overridable():
    assert render_with_source("V", "extracted", suffix_extracted="[auto]") == "V [auto]"


def test_kv_or_na_falls_back_to_caller_phrase():
    doc = Document()
    kv_or_na(doc, "Adresse", None, not_available=NA)
    assert doc.paragraphs[-1].text == f"• Adresse : {NA}"


def test_kv_or_na_requires_an_explicit_fallback_phrase():
    """La phrase de repli est éditoriale : pas de défaut dans un socle partagé."""
    doc = Document()
    with pytest.raises(TypeError):
        kv_or_na(doc, "Adresse", None)


def test_para_intro_uses_intense_quote_style():
    doc = Document()
    para_intro(doc, "Contexte")
    assert doc.paragraphs[-1].style.name == "Intense Quote"


@pytest.mark.parametrize(
    ("model", "keys", "expected"),
    [
        ({"name": " M "}, ("name",), "M"),
        ({"a": "", "b": "ok"}, ("a", "b"), "ok"),
        ({"n": 12}, ("n",), "12"),
        ({}, ("x",), None),
        (None, ("x",), None),
    ],
)
def test_model_meta_first_non_empty(model, keys, expected):
    assert model_meta(model, keys) == expected
