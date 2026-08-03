"""Blocs de rendu Word — briques d'écriture, sans opinion sur le document.

Chaque fonction rend **un bloc** et rend la main. Aucune n'en appelle une autre,
aucune n'impose d'ordre, aucune ne connaît de seuil métier. **Le MCP client
assemble le rapport.**

C'est une contrainte de conception, pas une omission. Un socle qui exposerait
``write_report(sections=[…])`` aurait déjà tranché ce qu'est un bon rapport :
quelles sections existent, dans quel ordre, avec quel ton. Le premier profil
servi imposerait alors sa forme éditoriale à tous les suivants — un rapport
client sous un nom générique, ce qui est plus insidieux qu'un rapport
ouvertement client, puisque plus rien ne le signale.

Les primitives ne connaissent donc ni « audit », ni « conformité », ni
« maquette ». Elles connaissent des titres, des lignes, des cellules et des
couleurs. Les libellés arrivent en paramètre ; la suite de tests interdit tout
défaut éditorial.

Les primitives de plus bas niveau (titres, ombrage, tableaux KPI, puces avec
repli) vivent dans :mod:`bim_reporting.word` ; ce module porte les blocs de plus
haut niveau qui les composent.
"""

from __future__ import annotations

import os
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from .theming import (
    BIMDATA_BLUE_NEUTRAL_LIGHT,
    BIMDATA_FONT_FALLBACK,
    BIMDATA_FONT_PRIMARY,
    BIMDATA_GRANITE,
    BIMDATA_GRANITE_LIGHT,
    BIMDATA_PRIMARY,
    BIMDATA_SECONDARY,
    BIMDATA_TERTIARY,
    BIMDATA_WHITE,
)
from .word import hex_to_rgb, shade_cell

#: Style de tableau par défaut, aligné sur la charte BIMData.
DEFAULT_TABLE_STYLE = "Light Grid Accent 1"

#: Largeur des blocs pleine largeur de la couverture.
_FULL_WIDTH_CM = 17

__all__ = [
    "DEFAULT_TABLE_STYLE",
    "BrandSpec",
    "document_base",
    "cover_page",
    "data_table",
    "status_cell",
    "findings_table",
    "bullet_list",
    "emphasis_paragraph",
]


@dataclass(frozen=True)
class BrandSpec:
    """Assets de marque d'une couverture.

    ``logo_path`` absent, illisible ou corrompu → repli sur ``wordmark``. Un
    livrable ne doit jamais échouer parce qu'un asset manque sur la machine qui
    le génère.
    """

    logo_path: str | os.PathLike | None = None
    wordmark: str = ""
    logo_width_cm: float = 6.5


# ── Base du document ──────────────────────────────────────────────────


def document_base(
    doc: Document,
    *,
    margins_cm: tuple[float, float, float, float] = (1.8, 1.8, 2.0, 2.0),
    font_name: str = BIMDATA_FONT_PRIMARY,
    font_fallback: str = BIMDATA_FONT_FALLBACK,
    font_size_pt: float = 10,
    color_hex: str = BIMDATA_GRANITE,
) -> None:
    """Applique marges et style ``Normal`` au document.

    ``margins_cm`` est ``(haut, bas, gauche, droite)``.

    Le bloc ``rFonts`` est indispensable : renseigner ``style.font.name`` ne
    suffit pas à ce que Word applique réellement la police à tous les scripts.
    """
    top, bottom, left, right = margins_cm
    section = doc.sections[0]
    section.top_margin = Cm(top)
    section.bottom_margin = Cm(bottom)
    section.left_margin = Cm(left)
    section.right_margin = Cm(right)

    style = doc.styles["Normal"]
    style.font.name = font_name
    style.font.size = Pt(font_size_pt)
    style.font.color.rgb = hex_to_rgb(color_hex)
    style_rpr = style.element.get_or_add_rPr()
    rfonts = style_rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        style_rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), font_name)
    rfonts.set(qn("w:hAnsi"), font_name)
    rfonts.set(qn("w:cs"), font_fallback)


# ── Couverture ────────────────────────────────────────────────────────


def cover_page(
    doc: Document,
    *,
    title: str,
    subtitle: str | None = None,
    meta_rows: Sequence[tuple[str, str]] = (),
    brand: BrandSpec | None = None,
    supertitle: str | None = None,
    meta_title: str | None = None,
) -> None:
    """Rend une page de couverture brandée : hero sombre, filet, bloc méta.

    **Signature volontairement neutre.** L'original portait ``project_name``,
    ``model_name``, ``version_label`` et ``framework_label`` : reprendre ces
    paramètres aurait fait entrer la notion de « maquette auditée » dans le
    socle. Les libellés sont assemblés par le client et arrivent ici comme des
    couples ``(intitulé, valeur)``.

    Args:
        title: titre principal, en blanc sur le hero.
        subtitle: ligne sous le titre (ton tertiaire).
        meta_rows: couples ``(intitulé, valeur)`` du bloc d'identification.
            Valeur vide → « — ». Y compris la date : ce socle n'en fabrique
            aucune, pour rester déterministe et laisser le fuseau au client.
        brand: logo et wordmark de repli. ``None`` → aucun visuel.
        supertitle: sur-titre jaune accent au-dessus du titre.
        meta_title: intitulé du bloc de métadonnées.
    """
    _cover_hero(doc, title=title, subtitle=subtitle, brand=brand, supertitle=supertitle)
    _cover_accent_rule(doc)
    _cover_meta_block(doc, meta_rows=meta_rows, meta_title=meta_title)


def _cover_hero(
    doc: Document,
    *,
    title: str,
    subtitle: str | None,
    brand: BrandSpec | None,
    supertitle: str | None,
) -> None:
    hero = doc.add_table(rows=1, cols=1)
    hero.autofit = False
    cell = hero.rows[0].cells[0]
    cell.width = Cm(_FULL_WIDTH_CM)
    shade_cell(cell, BIMDATA_PRIMARY)
    cell.text = ""

    logo_para = cell.paragraphs[0]
    logo_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    logo_para.paragraph_format.space_before = Pt(36)
    _render_brand(logo_para, brand)

    spacer = cell.add_paragraph()
    spacer.paragraph_format.space_after = Pt(10)

    if supertitle:
        para = cell.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run(supertitle)
        run.bold = True
        run.font.size = Pt(11)
        run.font.color.rgb = hex_to_rgb(BIMDATA_SECONDARY)

    para = cell.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run(title)
    run.bold = True
    run.font.size = Pt(24)
    run.font.color.rgb = hex_to_rgb(BIMDATA_WHITE)

    para = cell.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(48)
    if subtitle:
        run = para.add_run(subtitle)
        run.font.size = Pt(13)
        run.font.color.rgb = hex_to_rgb(BIMDATA_TERTIARY)


def _render_brand(paragraph, brand: BrandSpec | None) -> None:
    """Insère le logo, avec repli wordmark si l'asset est absent ou illisible."""
    if brand is None:
        return
    path = Path(brand.logo_path) if brand.logo_path else None
    if path is not None:
        run = paragraph.add_run()
        try:
            run.add_picture(str(path), width=Cm(brand.logo_width_cm))
            return
        except Exception:
            # Fichier corrompu ou format inattendu : on dégrade en texte plutôt
            # que de faire échouer la génération du livrable.
            run.text = brand.wordmark
            _style_wordmark(run)
            return
    if brand.wordmark:
        _style_wordmark(paragraph.add_run(brand.wordmark))


def _style_wordmark(run) -> None:
    run.font.color.rgb = hex_to_rgb(BIMDATA_WHITE)
    run.font.size = Pt(22)
    run.bold = True


def _cover_accent_rule(doc: Document) -> None:
    accent = doc.add_table(rows=1, cols=1)
    cell = accent.rows[0].cells[0]
    cell.width = Cm(_FULL_WIDTH_CM)
    shade_cell(cell, BIMDATA_SECONDARY)
    para = cell.paragraphs[0]
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    run = para.add_run(" ")
    run.font.size = Pt(2)


def _cover_meta_block(
    doc: Document, *, meta_rows: Sequence[tuple[str, str]], meta_title: str | None
) -> None:
    meta = doc.add_table(rows=1, cols=1)
    cell = meta.rows[0].cells[0]
    cell.width = Cm(_FULL_WIDTH_CM)
    shade_cell(cell, BIMDATA_BLUE_NEUTRAL_LIGHT)
    cell.text = ""

    first = cell.paragraphs[0]
    first.paragraph_format.space_before = Pt(14)
    if meta_title:
        run = first.add_run(meta_title)
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = hex_to_rgb(BIMDATA_GRANITE_LIGHT)

    for label, value in meta_rows:
        para = cell.add_paragraph()
        para.paragraph_format.space_before = Pt(2)
        para.paragraph_format.space_after = Pt(2)
        lbl = para.add_run(f"{label} : ")
        lbl.bold = True
        lbl.font.size = Pt(11)
        lbl.font.color.rgb = hex_to_rgb(BIMDATA_PRIMARY)
        val = para.add_run(value or "—")
        val.font.size = Pt(11)
        val.font.color.rgb = hex_to_rgb(BIMDATA_GRANITE)

    closing = cell.add_paragraph()
    closing.paragraph_format.space_after = Pt(14)


# ── Tableaux ──────────────────────────────────────────────────────────


def status_cell(cell, label: str, *, color: str, bold: bool = True) -> None:
    """Peint une cellule d'état : fond coloré, texte blanc.

    ``color`` est un hexadécimal **sans** ``#``. Aucune sémantique n'est
    attachée à la couleur : le socle ne sait pas ce qu'est « conforme ».
    """
    cell.text = label
    shade_cell(cell, color)
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.bold = bold


def _header_row(table, headers: Sequence[str]) -> None:
    cells = table.rows[0].cells
    for i, text in enumerate(headers):
        status_cell(cells[i], text, color=BIMDATA_PRIMARY)


def data_table(
    doc: Document,
    headers: Sequence[str],
    rows: Iterable[Sequence[str]],
    *,
    style: str = DEFAULT_TABLE_STYLE,
):
    """Tableau à en-tête peinte et lignes issues de données.

    Les valeurs sont écrites telles quelles : troncature, formatage et repli
    « — » relèvent du client, qui seul sait ce que ses colonnes contiennent.

    Returns:
        La table python-docx, pour un post-traitement éventuel (coloration
        d'une cellule via :func:`status_cell`, largeurs, …).
    """
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = style
    _header_row(table, headers)
    for values in rows:
        cells = table.add_row().cells
        for i, value in enumerate(values):
            if i < len(cells):
                cells[i].text = "" if value is None else str(value)
    return table


def findings_table(
    doc: Document,
    headers: Sequence[str],
    rows: Iterable[Sequence[str]],
    *,
    status_column: int = 0,
    status_colors: dict[str, str] | None = None,
    style: str = DEFAULT_TABLE_STYLE,
    empty_text: str | None = None,
):
    """Tableau dont une colonne est un état coloré.

    Généralisation du tableau d'anomalies : le socle ne connaît ni le modèle
    ``Finding``, ni les niveaux de sévérité. Le client projette ses objets en
    lignes de chaînes et fournit la table de couleurs.

    Args:
        status_column: index de la colonne à colorer.
        status_colors: ``{valeur: couleur hex}``. Une valeur absente n'est pas
            colorée — on ne devine pas une couleur par défaut.
        empty_text: paragraphe **en italique** rendu à la place du tableau si
            ``rows`` est vide. ``None`` → rien n'est écrit.

    Raises:
        ValueError: ``status_column`` hors des colonnes déclarées.

    Returns:
        La table, ou ``None`` si ``rows`` est vide.
    """
    # Validation UNE FOIS, contre les colonnes réelles du tableau. Vérifier
    # ligne par ligne contre ``len(values)`` laissait passer un index valide
    # dans une ligne plus longue que l'en-tête : la cellule n'existait alors
    # pas, et le crash ne se produisait qu'avec certaines données ET certaines
    # couleurs — le pire mode d'échec, invisible en test nominal.
    if not (0 <= status_column < len(headers)):
        raise ValueError(
            f"status_column={status_column} hors des {len(headers)} colonne(s) déclarée(s)"
        )

    rows = [list(r) for r in rows]
    if not rows:
        if empty_text is not None:
            paragraph = doc.add_paragraph()
            run = paragraph.add_run(empty_text)
            run.italic = True
        return None

    table = data_table(doc, headers, rows, style=style)
    colors = status_colors or {}
    for i, values in enumerate(rows, start=1):
        if status_column >= len(values):
            continue  # ligne plus courte que l'en-tête : rien à colorer
        value = str(values[status_column])
        color = colors.get(value)
        if color:
            status_cell(table.rows[i].cells[status_column], value, color=color)
    return table


# ── Blocs de texte ────────────────────────────────────────────────────


def bullet_list(doc: Document, items: Iterable[str], *, style: str = "List Bullet") -> None:
    """Liste à puces. Les items vides sont ignorés, jamais remplacés."""
    for item in items:
        if item:
            doc.add_paragraph(item, style=style)


def emphasis_paragraph(
    doc: Document,
    text: str,
    *,
    size_pt: float = 12,
    color_hex: str = BIMDATA_PRIMARY,
    bold: bool = True,
):
    """Paragraphe mis en valeur — une ligne forte, sans sémantique attachée.

    Returns:
        Le paragraphe, pour un enchaînement éventuel.
    """
    paragraph = doc.add_paragraph()
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.size = Pt(size_pt)
    run.font.color.rgb = hex_to_rgb(color_hex)
    return paragraph
