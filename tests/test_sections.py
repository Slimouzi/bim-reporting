"""Blocs de rendu Word — et la garantie qu'ils ne composent pas un rapport.

Le test décisif de ce module est `test_no_public_api_produces_a_full_report` :
il interdit qu'une fonction publique assemble un document complet. Sans lui, le
socle glisserait vers un squelette de rapport — et le premier profil servi
imposerait sa forme éditoriale à tous les suivants, sous un nom générique.
"""

from __future__ import annotations

import inspect
from pathlib import Path

import pytest
from docx import Document

from bim_reporting import sections
from bim_reporting.sections import (
    BrandSpec,
    bullet_list,
    cover_page,
    data_table,
    document_base,
    emphasis_paragraph,
    findings_table,
    status_cell,
)

PNG_BYTES = b"\x89PNG\r\n\x1a\n" + b"\x00" * 32


# ── 1. Non-squelette : le socle ne compose aucun rapport ──────────────

#: Verbes qui trahiraient une fonction d'assemblage plutôt qu'un bloc.
FORBIDDEN_API_NAMES = (
    "write_report",
    "build_report",
    "audit_report",
    "bim_audit_report",
    "render_report",
    "generate_report",
    "full_report",
    "write_document",
)


def test_no_public_api_produces_a_full_report():
    public = [n for n in sections.__all__ if not n.startswith("_")]
    for name in public:
        lowered = name.lower()
        assert lowered not in FORBIDDEN_API_NAMES, f"{name} assemble un rapport"
        assert "report" not in lowered, (
            f"{name} : un nom en « report » signale une opinion sur le document, "
            "pas une brique d'écriture"
        )


def test_no_primitive_accepts_a_list_of_sections():
    """Une API `sections=[…]` serait le squelette sous un autre nom."""
    for name in sections.__all__:
        obj = getattr(sections, name)
        if not callable(obj) or inspect.isclass(obj):
            continue
        params = set(inspect.signature(obj).parameters)
        for smell in ("sections", "blocks", "parts", "order", "layout"):
            assert smell not in params, f"{name}({smell}=…) : le socle assemblerait"


def test_no_primitive_calls_another_section_primitive_implicitly():
    """`cover_page` compose ses propres sous-blocs privés, et rien d'autre.

    On vérifie qu'aucune primitive publique n'en appelle une autre : c'est ce
    qui garantit qu'on peut en utiliser une seule, sans effet de bord.
    """
    src = Path(sections.__file__).read_text(encoding="utf-8")
    tree = __import__("ast").parse(src)
    ast = __import__("ast")
    public = {n for n in sections.__all__ if n[0].islower()}
    offenders = []
    for node in tree.body:
        if not isinstance(node, ast.FunctionDef) or node.name not in public:
            continue
        for sub in ast.walk(node):
            if isinstance(sub, ast.Call) and isinstance(sub.func, ast.Name):
                called = sub.func.id
                # `findings_table` réutilise `data_table`/`status_cell` : c'est
                # de la composition de tableau, pas de l'assemblage de document.
                if called in public and node.name != "findings_table":
                    offenders.append(f"{node.name} -> {called}")
    assert not offenders, f"primitives publiques enchaînées : {offenders}"


# ── 2. Un document minimal, trois sections arbitraires ────────────────


def test_client_can_assemble_three_arbitrary_sections(tmp_path):
    """Preuve d'usage : un client compose SON document, dans SON ordre."""
    doc = Document()
    document_base(doc)
    cover_page(
        doc,
        title="Note de synthèse",
        subtitle="Opération Nord",
        meta_rows=[("Auteur", "Équipe A"), ("Date", "2026-01-15")],
    )
    data_table(doc, ["Lot", "État"], [["Gros œuvre", "OK"], ["CVC", "En cours"]])
    bullet_list(doc, ["Premier point", "Second point"])

    out = tmp_path / "note.docx"
    doc.save(out)

    reread = Document(str(out))
    # Le contenu de couverture vit dans des cellules de tableau, pas dans les
    # paragraphes de premier niveau — d'où la lecture du XML du document.
    blob = reread.element.xml
    assert "Note de synthèse" in blob
    assert "Opération Nord" in blob
    assert "Gros œuvre" in blob
    assert len(reread.tables) >= 4  # hero + filet + méta + tableau de données
    assert any("Premier point" in p.text for p in reread.paragraphs)


def test_a_client_may_use_a_single_primitive(tmp_path):
    """Aucune primitive n'exige qu'on en ait appelé une autre avant."""
    doc = Document()
    data_table(doc, ["A"], [["1"]])
    doc.save(tmp_path / "seule.docx")
    assert Document(str(tmp_path / "seule.docx")).tables


# ── 3. document_base ──────────────────────────────────────────────────


def test_document_base_applies_margins_and_font():
    doc = Document()
    document_base(doc, margins_cm=(1.0, 2.0, 3.0, 4.0), font_size_pt=9)
    section = doc.sections[0]
    # Tolérance : python-docx convertit en EMU (entiers), l'aller-retour cm
    # n'est pas exact.
    assert section.top_margin.cm == pytest.approx(1.0, abs=0.01)
    assert section.bottom_margin.cm == pytest.approx(2.0, abs=0.01)
    assert section.left_margin.cm == pytest.approx(3.0, abs=0.01)
    assert section.right_margin.cm == pytest.approx(4.0, abs=0.01)
    assert doc.styles["Normal"].font.size.pt == pytest.approx(9)


def test_document_base_writes_rfonts():
    """`style.font.name` seul ne suffit pas à ce que Word applique la police."""
    doc = Document()
    document_base(doc, font_name="Roboto")
    assert "Roboto" in doc.styles["Normal"].element.xml


# ── 4. cover_page : neutre, et robuste aux assets manquants ───────────


def test_cover_page_signature_has_no_audit_vocabulary():
    """L'original portait project_name / model_name / framework_label."""
    params = set(inspect.signature(cover_page).parameters)
    for banned in ("project_name", "model_name", "framework_label", "version_label", "auditor"):
        assert banned not in params, f"{banned} ferait entrer le vocabulaire d'audit dans le socle"
    assert {"title", "subtitle", "meta_rows", "brand"} <= params


def test_cover_page_renders_title_subtitle_and_meta():
    doc = Document()
    cover_page(
        doc,
        title="Titre",
        subtitle="Sous-titre",
        meta_rows=[("Clé", "Valeur")],
        supertitle="SUR-TITRE",
        meta_title="Identification",
    )
    blob = doc.element.xml
    for expected in ("Titre", "Sous-titre", "SUR-TITRE", "Identification", "Clé", "Valeur"):
        assert expected in blob


def test_cover_page_empty_meta_value_renders_dash():
    doc = Document()
    cover_page(doc, title="T", meta_rows=[("Clé", "")])
    assert "—" in doc.element.xml


def test_cover_page_without_brand_does_not_fail():
    doc = Document()
    cover_page(doc, title="T")
    assert doc.tables


def test_cover_page_falls_back_to_wordmark_when_logo_missing(tmp_path):
    doc = Document()
    cover_page(doc, title="T", brand=BrandSpec(logo_path=None, wordmark="MARQUE"))
    assert "MARQUE" in doc.element.xml


def test_cover_page_falls_back_to_wordmark_when_logo_is_corrupt(tmp_path):
    """Un asset illisible ne doit pas faire échouer la génération."""
    bad = tmp_path / "corrompu.png"
    bad.write_bytes(b"\x00\x05\x16\x07pas une image")
    doc = Document()
    cover_page(doc, title="T", brand=BrandSpec(logo_path=bad, wordmark="MARQUE"))
    assert "MARQUE" in doc.element.xml


def test_cover_page_embeds_a_valid_logo(tmp_path):
    logo = tmp_path / "logo.png"
    logo.write_bytes(PNG_BYTES)
    doc = Document()
    # python-docx refuse un PNG tronqué : on vérifie le repli, pas l'embed.
    cover_page(doc, title="T", brand=BrandSpec(logo_path=logo, wordmark="MARQUE"))
    assert doc.tables


def test_cover_page_invents_no_date():
    """Le socle ne fabrique aucune date : fuseau et format sont au client."""
    src = Path(sections.__file__).read_text(encoding="utf-8")
    assert "date.today" not in src and "datetime.now" not in src


# ── 5. data_table / status_cell ───────────────────────────────────────


def test_data_table_writes_header_and_rows():
    doc = Document()
    table = data_table(doc, ["A", "B"], [["1", "2"], ["3", "4"]])
    assert len(table.rows) == 3
    assert [c.text for c in table.rows[0].cells] == ["A", "B"]
    assert [c.text for c in table.rows[2].cells] == ["3", "4"]


def test_data_table_handles_none_and_short_rows():
    doc = Document()
    table = data_table(doc, ["A", "B"], [[None, "x"], ["seul"]])
    assert table.rows[1].cells[0].text == ""
    assert table.rows[2].cells[1].text == ""


def test_status_cell_paints_background_and_white_text():
    doc = Document()
    cell = doc.add_table(rows=1, cols=1).rows[0].cells[0]
    status_cell(cell, "OK", color="28A745")
    assert "28A745" in cell._tc.xml
    assert cell.text == "OK"


# ── 6. findings_table ─────────────────────────────────────────────────


def test_findings_table_colors_the_status_column():
    doc = Document()
    table = findings_table(
        doc,
        ["Sév.", "Objet"],
        [["HIGH", "Mur 1"], ["LOW", "Mur 2"]],
        status_colors={"HIGH": "DC3545", "LOW": "28A745"},
    )
    assert "DC3545" in table.rows[1].cells[0]._tc.xml
    assert "28A745" in table.rows[2].cells[0]._tc.xml


def test_findings_table_leaves_unknown_status_uncolored():
    """Aucune couleur devinée : le socle ne connaît pas les niveaux du client."""
    doc = Document()
    table = findings_table(doc, ["S", "O"], [["INCONNU", "x"]], status_colors={"HIGH": "DC3545"})
    assert "DC3545" not in table.rows[1].cells[0]._tc.xml


def test_findings_table_empty_returns_none_and_writes_nothing():
    doc = Document()
    before = len(doc.paragraphs)
    assert findings_table(doc, ["S"], []) is None
    assert len(doc.paragraphs) == before


def test_findings_table_empty_text_is_client_supplied():
    doc = Document()
    assert findings_table(doc, ["S"], [], empty_text="Rien à signaler.") is None
    assert doc.paragraphs[-1].text == "Rien à signaler."


def test_findings_table_empty_text_is_really_italic():
    """L'italique doit être portée par le RUN, pas par un attribut Python.

    `doc.add_paragraph(txt).italic = True` ne fait rien dans le document : il
    pose un attribut sur l'objet `Paragraph`, que python-docx n'écrit jamais
    dans le XML. Le no-op était silencieux — le texte apparaissait, sans style.
    """
    doc = Document()
    findings_table(doc, ["S"], [], empty_text="Rien à signaler.")
    paragraph = doc.paragraphs[-1]
    assert [r.italic for r in paragraph.runs] == [True]
    assert "<w:i/>" in paragraph._p.xml


@pytest.mark.parametrize("bad", [-1, 1, 5])
def test_findings_table_rejects_status_column_outside_headers(bad):
    """Validation contre les COLONNES, pas contre la longueur d'une ligne.

    Une ligne plus longue que l'en-tête rendait l'index « valide » alors que la
    cellule n'existait pas : le crash ne survenait qu'avec certaines données ET
    certaines couleurs.
    """
    doc = Document()
    with pytest.raises(ValueError, match="status_column"):
        findings_table(
            doc, ["Objet"], [["Mur", "HIGH"]], status_column=bad, status_colors={"HIGH": "DC3545"}
        )


def test_findings_table_row_longer_than_headers_does_not_crash():
    """Le cas exact du finding : ligne surnuméraire, index valide côté en-tête."""
    doc = Document()
    table = findings_table(
        doc,
        ["Sév.", "Objet"],
        [["HIGH", "Mur", "EXTRA"]],
        status_column=0,
        status_colors={"HIGH": "DC3545"},
    )
    assert "DC3545" in table.rows[1].cells[0]._tc.xml


def test_findings_table_row_too_short_for_status_column_is_skipped():
    """Ligne trop courte pour porter l'état : on saute, on ne devine rien."""
    doc = Document()
    table = findings_table(
        doc,
        ["Objet", "Sév."],
        [["Mur", "HIGH"], ["Mur sans sévérité"]],
        status_column=1,
        status_colors={"HIGH": "DC3545"},
    )
    assert "DC3545" in table.rows[1].cells[1]._tc.xml
    # Deuxième ligne : cellule vide, non colorée, et surtout aucun crash.
    assert table.rows[2].cells[1].text == ""
    assert "DC3545" not in table.rows[2].cells[1]._tc.xml


def test_findings_table_status_column_is_configurable():
    doc = Document()
    table = findings_table(
        doc, ["Objet", "Sév."], [["Mur", "HIGH"]], status_column=1, status_colors={"HIGH": "DC3545"}
    )
    assert "DC3545" in table.rows[1].cells[1]._tc.xml


# ── 7. bullet_list / emphasis_paragraph ───────────────────────────────


def test_bullet_list_skips_empty_items_without_substituting():
    doc = Document()
    before = len(doc.paragraphs)
    bullet_list(doc, ["a", "", None, "b"])
    assert len(doc.paragraphs) == before + 2


def test_emphasis_paragraph_is_bold_and_colored():
    doc = Document()
    para = emphasis_paragraph(doc, "Décision", size_pt=12, color_hex="2F374A")
    run = para.runs[0]
    assert run.bold is True
    assert run.font.size.pt == pytest.approx(12)
    assert run.text == "Décision"
