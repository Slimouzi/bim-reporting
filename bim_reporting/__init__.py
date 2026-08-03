"""bim-reporting — socle générique de rendu des livrables BIM.

Primitives de mise en forme Word et Excel, graphiques, export PDF et charte
BIMData. Ce package ne connaît **aucun** maître d'ouvrage, aucun référentiel
contractuel, aucune structure de rapport : il fournit les briques, le MCP client
compose le livrable.

C'est une contrainte tenue, pas une intention : la suite de tests interdit tout
import d'un MCP et tout vocabulaire client dans le code du package. Sans cette
règle, le premier profil servi imposerait sa forme à tous les suivants.

Modules :

- :mod:`bim_reporting.theming` — palette et typographie BIMData (tokens seuls ;
  les cartes indexées par un énuméré métier restent chez le consommateur)
- :mod:`bim_reporting.brand` — résolution des assets de marque (logos)
- :mod:`bim_reporting.word` — primitives python-docx
- :mod:`bim_reporting.excel` — primitives xlsxwriter + garde-fou d'injection
  de formule
- :mod:`bim_reporting.charts` — camembert / barres (matplotlib, import paresseux)
- :mod:`bim_reporting.pdf` — conversion .docx → .pdf best-effort
- :mod:`bim_reporting.sections` — blocs de rendu Word de plus haut niveau
  (couverture, tableaux, listes). **Des blocs, jamais un rapport** : aucune
  fonction n'assemble un document complet, n'impose d'ordre de sections ni ne
  connaît de seuil métier. Le MCP client assemble.
"""

from __future__ import annotations

from . import brand, charts, excel, pdf, sections, theming, word

__all__ = ["brand", "charts", "excel", "pdf", "sections", "theming", "word"]

__version__ = "0.2.0"
