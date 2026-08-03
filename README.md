# bim-reporting

Socle **générique** de rendu des livrables BIM : primitives Word et Excel,
graphiques, export PDF et charte BIMData.

Ce package ne connaît aucun maître d'ouvrage, aucun référentiel contractuel,
aucune structure de rapport. Il fournit les briques ; le MCP client compose le
livrable. C'est ce qui permet à plusieurs profils AMO de partager le même rendu
sans hériter du rapport d'un autre.

## Modules

| Module | Contenu |
|---|---|
| `bim_reporting.theming` | Palette et typographie BIMData (tokens) |
| `bim_reporting.brand` | Résolution des assets de marque (logos) |
| `bim_reporting.word` | Primitives python-docx : titres, filets, ombrage, tableaux KPI, sauts, puces |
| `bim_reporting.excel` | Primitives xlsxwriter + **garde-fou d'injection de formule** |
| `bim_reporting.charts` | Camembert / barres (matplotlib, import paresseux) |
| `bim_reporting.pdf` | Conversion `.docx` → `.pdf` best-effort (LibreOffice) |
| `bim_reporting.sections` | Blocs Word de plus haut niveau : couverture, tableaux, listes, mises en valeur |

## Ce qui n'y est pas, et pourquoi

`bim_reporting.sections` rend des **blocs**, jamais un rapport. Aucune fonction
n'assemble un document complet, n'impose d'ordre de sections, ni ne connaît de
seuil métier — **le MCP client assemble**.

C'est une contrainte de conception, pas une omission. Un socle qui exposerait
`write_report(sections=[…])` aurait déjà tranché ce qu'est un bon rapport :
quelles sections existent, dans quel ordre, avec quel ton. Le premier profil
servi imposerait alors sa forme éditoriale à tous les suivants — un rapport
client sous un nom générique, plus insidieux qu'un rapport ouvertement client
puisque plus rien ne le signale. `tests/test_sections.py` interdit qu'une API
publique porte un nom en « report » ou accepte un paramètre `sections=`.

Pas de narration, pas de modèle de contexte projet.
L'enchaînement des sections d'un livrable et son texte sont la signature d'un
AMO, pas une brique partagée : les héberger ici obligerait tout nouveau profil à
publier le rapport d'un autre.

Même raison pour les cartes indexées par un énuméré métier — couleurs de
sévérité, couleurs de thème d'audit. Elles restent chez le consommateur et sont
passées en paramètre (`build_formats(wb, severity_colors=...)`,
`pie_chart(values, colors_map, ...)`).

La règle est **testée**, pas seulement écrite : `tests/test_purity.py` échoue si
un module du package importe un paquet MCP ou contient du vocabulaire client.

## Garde-fou d'injection de formule

`excel.neutralize_formula` préfixe d'une apostrophe toute chaîne commençant par
`=`, `+`, `-` ou `@`, pour qu'Excel ne l'interprète pas comme une formule. Les
valeurs non-textuelles passent inchangées (Excel les écrit en types natifs).
Utilisé systématiquement via `excel.write_safe`, et combiné à
`Workbook(..., {"strings_to_formulas": False})` côté appelant.

Les libellés d'un livrable BIM viennent de fichiers IFC, de DOE et de
catalogues — donc de sources externes potentiellement hostiles.

## Installation

```bash
# Non publié sur PyPI : résolu par tag Git immuable.
pip install "git+https://github.com/Slimouzi/bim-reporting.git@bim-reporting-v0.2.0"
```

Dépendances runtime : `python-docx`, `xlsxwriter`. `matplotlib` est un **extra**
(`bim-reporting[charts]`) — un consommateur qui ne produit pas de graphique ne
paie ni l'installation ni les ~330 ms d'import.

Aucune dépendance first-party : ce package est une feuille du graphe.

## Exemple

```python
from docx import Document
from bim_reporting.word import add_heading, kpi_table, kv_or_na
from bim_reporting.brand import find_logo

doc = Document()
add_heading(doc, "Synthèse", level=1)
kpi_table(doc, [("Éléments", "1 024"), ("Anomalies", "12")])
kv_or_na(
    doc, "Adresse", None,
    not_available="Information non disponible dans les documents fournis.",
)
```

`not_available` est obligatoire et sans défaut : la phrase de repli s'imprime
telle quelle dans le livrable, donc elle appartient au MCP client.

## Tests

```bash
pip install -e ".[dev]"
pytest -q
ruff check bim_reporting tests && ruff format --check bim_reporting tests
```

## Provenance

Extrait de `audit-bim-i3f` (`audit_bim/reporting/`), corps de fonctions repris
**verbatim**. Deux écarts documentés dans le code :

- `brand.find_logo(..., search_from=...)` — la recherche « sibling » remonte
  depuis un fichier de référence. Une fois le module installé en dépendance,
  `__file__` pointe dans `site-packages` : sans ce paramètre, le logo
  disparaîtrait des livrables **sans erreur**, l'absence de logo dégradant
  silencieusement vers le wordmark.
- `pdf` lit `BIM_REPORTING_SOFFICE` puis, pour compatibilité,
  `AUDIT_BIM_SOFFICE`.

## Licence

Apache-2.0.
