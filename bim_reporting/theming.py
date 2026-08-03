"""Charte BIMData — tokens exécutables (palette + typographie).

Migré **verbatim** depuis ``audit_bim/reporting/theming.py`` : les valeurs
hexadécimales sont inchangées, seuls la docstring et le périmètre le sont.

Ce module ne contient que ce qui relève de la **marque**. Les cartes
sémantiques — couleurs de sévérité (feux tricolores) et couleurs de thème
d'audit — restent chez le consommateur : elles sont indexées par des énumérés
métier que ce package ne connaît pas, et les figer ici obligerait un futur MCP à
hériter du vocabulaire d'un autre. Les fonctions qui en ont besoin
(:func:`bim_reporting.excel.build_formats`, :func:`bim_reporting.charts.pie_chart`)
les reçoivent en paramètre.

Attributs de marque BIMData (Simplicity / Modernity / Technology / Scalable) :
palette sobre, primaire bleu ardoise ``#2F374A`` et accent jaune ``#F9C72C``,
typographie Roboto / Arial.
"""

from __future__ import annotations

# ── Palette BIMData (hex sans #) ──────────────────────────────────────
# Source : BIMData — Brand Guidelines 2022 v1.0.
#
# Primaires (cœur de l'identité de marque).
BIMDATA_PRIMARY = "2F374A"  # bleu ardoise : fonds sombres, titres, couverture
BIMDATA_SECONDARY = "F9C72C"  # jaune accent : filets, supertitles, mise en valeur
BIMDATA_ROYAL_BLUE = "3375DD"  # bleu royal : liens, accents secondaires
BIMDATA_WHITE = "FFFFFF"  # texte sur fond sombre, respiration
BIMDATA_GRANITE = "606060"  # texte secondaire, légendes
# Secondaires (mise en valeur, compléments du primaire).
BIMDATA_BLACK = "000000"  # texte strict (contraintes monochromes)
BIMDATA_GRANITE_LIGHT = "7A7A7A"  # texte secondaire clair
BIMDATA_SILVER_DARK = "BDBDBD"  # filets, bordures, séparateurs
BIMDATA_SILVER_LIGHT = "F7F7F7"  # fonds de page légers
BIMDATA_BLUE_NEUTRAL_LIGHT = "F0F5FF"  # fonds d'encadrés et tableaux
# Tertiaire dérivé : light slate lisible sur fond primaire sombre
# (sous-titres de couverture). Pas un token officiel mais cohérent.
BIMDATA_TERTIARY = "D6DEEB"
# États UI étendus (pour usage ponctuel / cohérence avec l'app web).
BIMDATA_HIGH = "FF3D1E"  # rouge vif
BIMDATA_WARNING = "FF9100"  # orange
BIMDATA_SUCCESS = "00AF50"  # vert

# Typographie BIMData — Roboto avec fallback Arial pour Word/Excel.
BIMDATA_FONT_PRIMARY = "Roboto"
BIMDATA_FONT_FALLBACK = "Arial"

__all__ = [
    "BIMDATA_PRIMARY",
    "BIMDATA_SECONDARY",
    "BIMDATA_ROYAL_BLUE",
    "BIMDATA_WHITE",
    "BIMDATA_GRANITE",
    "BIMDATA_BLACK",
    "BIMDATA_GRANITE_LIGHT",
    "BIMDATA_SILVER_DARK",
    "BIMDATA_SILVER_LIGHT",
    "BIMDATA_BLUE_NEUTRAL_LIGHT",
    "BIMDATA_TERTIARY",
    "BIMDATA_HIGH",
    "BIMDATA_WARNING",
    "BIMDATA_SUCCESS",
    "BIMDATA_FONT_PRIMARY",
    "BIMDATA_FONT_FALLBACK",
]
