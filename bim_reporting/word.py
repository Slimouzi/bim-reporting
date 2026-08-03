"""Primitives de rendu Word (python-docx) — charte BIMData, sans métier.

Migré **verbatim** depuis ``audit_bim/reporting/word_report.py`` : les corps de
fonctions sont inchangés, seuls les noms perdent leur préfixe ``_`` (ils
deviennent une API publique) et les valeurs de traçabilité deviennent des
paramètres au lieu de constantes de module.

Périmètre : mise en forme de document uniquement — titres, filets d'accent,
ombrage de cellule, tableaux clé/valeur, sauts de section, puces avec repli.
**Aucune section de rapport, aucune narration, aucun référentiel.** Les sections
d'un livrable (couverture, méthodologie, résultats, conclusion) appartiennent au
MCP client : leur enchaînement et leur texte sont sa signature, pas une brique
partagée. Un socle qui les imposerait obligerait tout nouveau profil à publier
le rapport d'un autre.
"""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from .theming import (
    BIMDATA_BLUE_NEUTRAL_LIGHT,
    BIMDATA_FONT_FALLBACK,
    BIMDATA_FONT_PRIMARY,
    BIMDATA_PRIMARY,
    BIMDATA_SECONDARY,
)

#: Suffixes de traçabilité par défaut (cf. :func:`render_with_source`).
#:
#: Neutralisés en v0.2.0 : le défaut nommait le sujet d'un type de document
#: précis, que le socle imprimait donc chez tous les autres consommateurs. Ceux
#: qui tiennent à une formulation particulière la passent en paramètre.
DEFAULT_SOURCE_SUFFIX_EXTRACTED = "(déduit de la source — à confirmer)"
DEFAULT_SOURCE_SUFFIX_DEDUCED = "(déduit par heuristique — à confirmer)"

__all__ = [
    "DEFAULT_SOURCE_SUFFIX_EXTRACTED",
    "DEFAULT_SOURCE_SUFFIX_DEDUCED",
    "hex_to_rgb",
    "shade_cell",
    "add_heading",
    "section_break",
    "kpi_table",
    "para_intro",
    "kv_or_na",
    "render_with_source",
    "model_meta",
]


def render_with_source(
    value: str,
    source: str,
    *,
    suffix_extracted: str = DEFAULT_SOURCE_SUFFIX_EXTRACTED,
    suffix_deduced: str = DEFAULT_SOURCE_SUFFIX_DEDUCED,
) -> str:
    """Ajoute un suffixe de traçabilité selon la source du champ.

    - ``"user"`` → valeur brute (fiable, fournie par l'utilisateur).
    - ``"extracted"`` → valeur + ``suffix_extracted``.
    - ``"deduced"`` → valeur + ``suffix_deduced``.
    - autre / ``"missing"`` → valeur brute (le caller a déjà géré le None).

    Les deux suffixes ont un défaut neutre ; un consommateur qui veut sa propre
    formulation la passe explicitement.
    """
    if not value:
        return value
    if source == "extracted":
        return f"{value} {suffix_extracted}"
    if source == "deduced":
        return f"{value} {suffix_deduced}"
    return value


def hex_to_rgb(h: str) -> RGBColor:
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def shade_cell(cell, hex_color: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def add_heading(doc: Document, text: str, level: int = 1):
    """H1/H2/... colorés en BIMData Primary, font Roboto/Arial.

    Pour les H1, on ajoute un filet d'accent jaune (BIMData Secondary)
    sous le titre — la charte BIMData utilise le jaune ``#F9C72C`` comme
    couleur d'accent, pas comme couleur dominante.
    """
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = hex_to_rgb(BIMDATA_PRIMARY)
        run.font.name = BIMDATA_FONT_PRIMARY
        # rFonts est nécessaire pour que Word applique vraiment la
        # police (le nom dans run.font.name ne suffit pas seul).
        rpr = run._element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        rfonts.set(qn("w:ascii"), BIMDATA_FONT_PRIMARY)
        rfonts.set(qn("w:hAnsi"), BIMDATA_FONT_PRIMARY)
        rfonts.set(qn("w:cs"), BIMDATA_FONT_FALLBACK)
    if level == 1:
        # Filet d.accent jaune : paragraphe minuscule entièrement shadé.
        accent = doc.add_paragraph()
        accent.paragraph_format.space_before = Pt(0)
        accent.paragraph_format.space_after = Pt(6)
        pPr = accent._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), BIMDATA_SECONDARY)
        pPr.append(shd)
        # On force une hauteur de ligne ultra-courte pour obtenir un filet.
        run = accent.add_run(" ")
        run.font.size = Pt(2)
    return h


def section_break(doc: Document):
    """Attache un saut de page au dernier paragraphe existant.

    Évite la création d'un paragraphe vide additionnel — qui se rend en marge
    gauche dans certains visionneurs (Quick Look macOS, par ex.) comme un
    petit marqueur indésirable.
    """
    if doc.paragraphs:
        last = doc.paragraphs[-1]
        run = last.add_run()
        run.add_break(WD_BREAK.PAGE)
    else:
        doc.add_page_break()


def kpi_table(doc: Document, kpis: list[tuple[str, str]]):
    tbl = doc.add_table(rows=len(kpis), cols=2)
    tbl.autofit = True
    for i, (k, v) in enumerate(kpis):
        row = tbl.rows[i]
        c0, c1 = row.cells
        c0.text = k
        c1.text = str(v)
        c0.width = Cm(8)
        c1.width = Cm(6)
        # Colonne libellé sur fond Blue Neutral Light (charte BIMData).
        shade_cell(c0, BIMDATA_BLUE_NEUTRAL_LIGHT)
        for run in c0.paragraphs[0].runs:
            run.bold = True


def model_meta(model: dict, keys: tuple[str, ...]) -> str | None:
    """Premier champ non vide du dict modèle parmi ``keys``."""
    for k in keys:
        v = (model or {}).get(k)
        if isinstance(v, str) and v.strip():
            return v.strip()
        if isinstance(v, (int, float)):
            return str(v)
    return None


def para_intro(doc: Document, text: str) -> None:
    """Paragraphe d'introduction (Intense Quote) pour situer une section."""
    doc.add_paragraph(text, style="Intense Quote")


def kv_or_na(
    doc: Document,
    label: str,
    value: str | None,
    *,
    source: str = "user",
    not_available: str,
    suffix_extracted: str = DEFAULT_SOURCE_SUFFIX_EXTRACTED,
    suffix_deduced: str = DEFAULT_SOURCE_SUFFIX_DEDUCED,
) -> None:
    """Bullet « Label : valeur » avec fallback ``not_available``.

    ``not_available`` est **obligatoire** et sans défaut : la phrase de repli est
    éditoriale (elle apparaît telle quelle dans le livrable), donc elle relève du
    MCP client. Un défaut ici s'imprimerait un jour dans le rapport de quelqu'un
    d'autre.
    """
    if value and value.strip():
        rendered = render_with_source(
            value.strip(),
            source,
            suffix_extracted=suffix_extracted,
            suffix_deduced=suffix_deduced,
        )
    else:
        rendered = not_available
    doc.add_paragraph(f"• {label} : {rendered}", style="List Bullet")
