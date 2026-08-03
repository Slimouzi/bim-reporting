"""Primitives de rendu Excel (xlsxwriter) — charte BIMData + garde-fou injection.

Migré **verbatim** depuis ``audit_bim/reporting/xlsx_annex.py`` : corps
inchangés, noms sans préfixe ``_``, et la palette de sévérité passe en paramètre
de :func:`build_formats` au lieu d'être importée du module d'audit.

Le cœur de ce module est un **garde-fou de sécurité** : toute chaîne issue de
données externes (IFC, DOE, findings, catalogues) est neutralisée avant écriture
pour interdire l'injection de formule Excel. Il n'avait rien à faire dans un
pack de rapport client — chaque nouveau consommateur aurait dû le réimplémenter,
ou l'oublier.
"""

from __future__ import annotations

from typing import Any

import xlsxwriter

from .theming import (
    BIMDATA_BLUE_NEUTRAL_LIGHT,
    BIMDATA_FONT_PRIMARY,
    BIMDATA_GRANITE,
    BIMDATA_PRIMARY,
    BIMDATA_SECONDARY,
)

#: Préfixes interprétés par Excel comme formules. CSV injection / XLSX formula
#: injection — cf. OWASP « Formula Injection (CSV Injection) ». La tabulation et
#: le retour chariot en font partie : ils permettent de faire démarrer une
#: formule après un caractère invisible, et sont donc les plus faciles à oublier.
FORMULA_TRIGGERS = ("=", "+", "-", "@", "\t", "\r")

__all__ = [
    "FORMULA_TRIGGERS",
    "neutralize_formula",
    "fmt_cell",
    "write_safe",
    "build_formats",
]


def neutralize_formula(v: Any) -> Any:
    """Neutralise une cellule texte qui commencerait par un caractère
    interprété comme formule par Excel — cf. :data:`FORMULA_TRIGGERS`
    (``=`` ``+`` ``-`` ``@`` ainsi que tabulation et retour chariot).

    Les valeurs non-textuelles (int, float, bool, date) sont rendues
    inchangées : Excel les écrit comme types natifs, sans risque.

    Combiné avec ``Workbook(.., {"strings_to_formulas": False})``, cette
    fonction protège contre l'injection de formules via les libellés
    issus de données externes potentiellement hostiles.
    """
    if isinstance(v, str) and v and v[0] in FORMULA_TRIGGERS:
        return "'" + v
    return v


def fmt_cell(v: Any) -> str:
    """Convertit une valeur arbitraire en chaîne *sûre* pour Excel.

    Toute chaîne issue de données externes est passée par
    :func:`neutralize_formula` pour interdire l'injection de formule via une
    valeur commençant par l'un des :data:`FORMULA_TRIGGERS`.
    """
    if v is None:
        return ""
    if isinstance(v, (list, tuple)):
        sample = list(v)[:8]
        more = " …" if len(v) > 8 else ""
        return neutralize_formula(", ".join(map(str, sample)) + more)
    if isinstance(v, dict):
        return neutralize_formula("; ".join(f"{k}={vv}" for k, vv in v.items()))
    return neutralize_formula(str(v))


def write_safe(ws, row, col, value, fmt=None):
    """Wrapper unique sur ``ws.write`` qui *neutralise* toujours la valeur.

    Tous les onglets d'un classeur doivent passer par cette fonction pour les
    valeurs issues de données externes. Pour les libellés statiques (titres,
    en-têtes), l'usage est aussi safe par construction — la neutralisation ne
    s'applique que si la chaîne commence par un caractère piège.

    Args:
        ws: worksheet xlsxwriter.
        row: index de ligne (0-indexed) ou notation A1 si str.
        col: index de colonne (0-indexed).
        value: valeur arbitraire (str / number / bool / None).
        fmt: format xlsxwriter optionnel.
    """
    safe = neutralize_formula(value) if value is not None else ""
    if isinstance(row, str):
        # Notation A1 — ws.write accepte (cell_str, value, fmt)
        if fmt is not None:
            ws.write(row, safe, fmt)
        else:
            ws.write(row, safe)
    else:
        if fmt is not None:
            ws.write(row, col, safe, fmt)
        else:
            ws.write(row, col, safe)


def build_formats(
    wb: xlsxwriter.Workbook,
    *,
    severity_colors: dict[str, str] | None = None,
) -> dict:
    """Construit le jeu de formats brandé BIMData.

    Tous les formats partagent la police Roboto (charte BIMData) avec
    fallback Arial. XlsxWriter ne supporte pas la déclaration de
    fallback, donc on configure ``font_name=Roboto`` ; si Roboto n'est
    pas installée sur le poste qui ouvre le fichier, Excel substitue
    automatiquement la police par défaut (Calibri / Arial) — le rendu
    reste propre.

    Args:
        wb: classeur xlsxwriter.
        severity_colors: ``{niveau: couleur hex}`` produisant un format
            ``sev_<niveau>`` par entrée. Passé par le consommateur : les
            niveaux de sévérité sont une convention métier que ce socle ne
            connaît pas. ``None`` → aucun format de sévérité.
    """

    def _font(**kwargs) -> dict:
        return {"font_name": BIMDATA_FONT_PRIMARY, **kwargs}

    fmts = {
        "title": wb.add_format(
            _font(
                bold=True,
                font_size=18,
                font_color=BIMDATA_PRIMARY,
                align="left",
            )
        ),
        "supertitle": wb.add_format(
            _font(
                bold=True,
                font_size=9,
                font_color=BIMDATA_GRANITE,
                align="left",
            )
        ),
        "h2": wb.add_format(_font(bold=True, font_size=12, font_color=BIMDATA_PRIMARY)),
        "header": wb.add_format(
            _font(
                bold=True,
                bg_color=BIMDATA_PRIMARY,
                font_color="FFFFFF",
                align="center",
                valign="vcenter",
                border=1,
                text_wrap=True,
            )
        ),
        # Filet jaune d.accent (BIMData Secondary) : utilisable comme bordure haute / surligneur.
        "accent_filet": wb.add_format(_font(bg_color=BIMDATA_SECONDARY, font_size=2)),
        # Alternance de lignes en Blue Neutral Light (#F0F5FF, charte BIMData).
        "row_alt": wb.add_format(
            _font(bg_color=BIMDATA_BLUE_NEUTRAL_LIGHT, border=1, text_wrap=True, valign="top")
        ),
        # Lignes neutres : blanc Excel par défaut pour conserver le
        # contraste zébré avec ``row_alt`` (BIMData White / respiration).
        "row": wb.add_format(_font(border=1, text_wrap=True, valign="top")),
        "kpi_key": wb.add_format(
            _font(
                bold=True, bg_color=BIMDATA_BLUE_NEUTRAL_LIGHT, border=1, font_color=BIMDATA_PRIMARY
            )
        ),
        "kpi_val": wb.add_format(_font(border=1, align="right")),
        "label": wb.add_format(_font(bold=True)),
    }
    for sev, color in (severity_colors or {}).items():
        fmts[f"sev_{sev}"] = wb.add_format(
            _font(
                bg_color=color,
                font_color="FFFFFF",
                border=1,
                bold=True,
                align="center",
            )
        )
    return fmts
