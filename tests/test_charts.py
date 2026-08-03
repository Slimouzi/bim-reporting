"""Graphiques : PNG valides, regroupement des petites tranches, import paresseux."""

from __future__ import annotations

import sys

from bim_reporting.charts import bar_chart, pie_chart

PNG_MAGIC = b"\x89PNG"


def test_matplotlib_is_not_imported_at_package_import():
    """L'import paresseux est la raison d'être de `plt()` — on le vérifie."""
    for mod in [m for m in sys.modules if m.startswith("matplotlib")]:
        del sys.modules[mod]
    for mod in [m for m in sys.modules if m.startswith("bim_reporting")]:
        del sys.modules[mod]

    import bim_reporting  # noqa: F401

    assert not any(m.startswith("matplotlib") for m in sys.modules)


def test_pie_chart_returns_png():
    buf = pie_chart({"A": 10, "B": 5}, {"A": "3375DD", "B": "F9C72C"}, "Titre")
    assert buf.read(4) == PNG_MAGIC


def test_pie_chart_handles_empty_values():
    buf = pie_chart({}, {}, "Vide", empty_label="Rien à afficher")
    assert buf.read(4) == PNG_MAGIC


def test_pie_chart_groups_small_slices():
    # 1 sur 1000 = 0,1 % < seuil 2 % → regroupé, sans lever.
    values = {"Gros": 999, "Miette": 1}
    buf = pie_chart(values, {"Gros": "2F374A"}, "Regroupement")
    assert buf.read(4) == PNG_MAGIC


def test_pie_chart_threshold_is_tunable():
    buf = pie_chart({"A": 999, "B": 1}, {}, "T", other_threshold=0.0)
    assert buf.read(4) == PNG_MAGIC


def test_bar_chart_returns_png_with_optional_label():
    buf = bar_chart({"A": 3, "B": 1}, {"A": "00AF50"}, "Barres", y_label="Nb")
    assert buf.read(4) == PNG_MAGIC


def test_unknown_label_falls_back_to_default_color():
    # Aucune couleur fournie : le défaut interne évite un KeyError.
    assert pie_chart({"Inconnu": 4}, {}, "T").read(4) == PNG_MAGIC
    assert bar_chart({"Inconnu": 4}, {}, "T").read(4) == PNG_MAGIC
