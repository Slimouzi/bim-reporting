"""Graphiques de livrables (matplotlib) — camembert et barres.

Migré **verbatim** depuis ``audit_bim/reporting/word_report.py`` : corps
inchangés, noms sans préfixe ``_``, et les libellés éditoriaux (« Autres »,
axe Y) deviennent des paramètres.

matplotlib est importé **paresseusement** (:func:`plt`) : ~330 ms payés
uniquement à la génération d'un graphique, jamais au démarrage d'un serveur MCP
ou d'une CLI. C'est aussi ce qui permet de le laisser en extra optionnel
(``pip install bim-reporting[charts]``).

Les couleurs sont passées en ``colors_map`` : ce package ne connaît ni les
thèmes d'audit ni les niveaux de sévérité du consommateur.
"""

from __future__ import annotations

import io

#: Seuil sous lequel une tranche de camembert est regroupée.
DEFAULT_PIE_OTHER_THRESHOLD = 0.02  # tranches < 2 % regroupées

__all__ = ["DEFAULT_PIE_OTHER_THRESHOLD", "plt", "pie_chart", "bar_chart"]


def plt():
    """Import paresseux de matplotlib (~330 ms) — payé uniquement à la
    génération d'un graphique, pas au démarrage du serveur MCP/CLI."""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    return plt


def pie_chart(
    values: dict[str, int],
    colors_map: dict[str, str],
    title: str,
    *,
    other_label: str = "Autres",
    empty_label: str = "Aucune donnée",
    other_threshold: float = DEFAULT_PIE_OTHER_THRESHOLD,
) -> io.BytesIO:
    """Camembert avec regroupement des tranches < 2 % et légende externe.

    Les labels en bordure se chevauchent dès qu'on a plusieurs tranches < 1 % ;
    on bascule donc sur une légende latérale pour rester lisible.
    """
    _plt = plt()
    fig, ax = _plt.subplots(figsize=(7.0, 4.5), dpi=140)
    total = sum(values.values())
    if total == 0:
        ax.text(0.5, 0.5, empty_label, ha="center", va="center")
        ax.axis("off")
        ax.set_title(title, fontsize=11)
        buf = io.BytesIO()
        fig.tight_layout()
        fig.savefig(buf, format="png", bbox_inches="tight")
        _plt.close(fig)
        buf.seek(0)
        return buf

    # Trier décroissant + grouper les tranches négligeables
    items = sorted(values.items(), key=lambda kv: -kv[1])
    big: list[tuple[str, int]] = []
    small_sum = 0
    for k, v in items:
        if v / total < other_threshold:
            small_sum += v
        else:
            big.append((k, v))
    if small_sum > 0:
        big.append((other_label, small_sum))

    labels = [k for k, _ in big]
    sizes = [v for _, v in big]
    colors = [f"#{colors_map.get(lbl, 'BFBFBF')}" for lbl in labels]

    # Affiche % directement sur les tranches mais pas les labels (légende externe)
    wedges, _texts, autotexts = ax.pie(
        sizes,
        colors=colors,
        autopct=lambda pct: f"{pct:.0f}%" if pct >= 3 else "",
        startangle=90,
        textprops={"fontsize": 9, "color": "white", "weight": "bold"},
        pctdistance=0.72,
    )
    ax.axis("equal")
    ax.set_title(title, fontsize=11)

    # Légende externe avec libellé + valeur absolue
    legend_labels = [
        f"{lbl}  ({s:,})".replace(",", " ") for lbl, s in zip(labels, sizes, strict=True)
    ]
    ax.legend(
        wedges,
        legend_labels,
        loc="center left",
        bbox_to_anchor=(1.0, 0.5),
        fontsize=9,
        frameon=False,
    )

    buf = io.BytesIO()
    fig.tight_layout()
    fig.savefig(buf, format="png", bbox_inches="tight")
    _plt.close(fig)
    buf.seek(0)
    return buf


def bar_chart(
    values: dict[str, int],
    colors_map: dict[str, str],
    title: str,
    *,
    y_label: str = "",
) -> io.BytesIO:
    _plt = plt()
    fig, ax = _plt.subplots(figsize=(6.5, 3.5), dpi=140)
    labels = list(values.keys())
    sizes = list(values.values())
    colors = [f"#{colors_map.get(lbl, '888888')}" for lbl in labels]
    ax.bar(labels, sizes, color=colors)
    for i, v in enumerate(sizes):
        ax.text(i, v, str(v), ha="center", va="bottom", fontsize=9)
    ax.set_title(title, fontsize=11)
    ax.set_ylabel(y_label)
    _plt.xticks(rotation=20, ha="right", fontsize=9)
    buf = io.BytesIO()
    fig.tight_layout()
    fig.savefig(buf, format="png", bbox_inches="tight")
    _plt.close(fig)
    buf.seek(0)
    return buf
