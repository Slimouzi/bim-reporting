"""Résolution des assets de marque + export PDF best-effort.

Le test le plus important ici est `test_search_from_changes_the_sibling_root` :
c'est la régression qu'un déménagement de module provoque **en silence**, parce
que l'absence de logo dégrade proprement vers le wordmark au lieu de lever.
"""

from __future__ import annotations

import pytest

from bim_reporting.brand import WORDMARK, find_brand_kit_dir, find_logo
from bim_reporting.pdf import docx_to_pdf

PNG_BYTES = b"\x89PNG\r\n\x1a\n" + b"\x00" * 32
APPLEDOUBLE_BYTES = b"\x00\x05\x16\x07" + b"\x00" * 32


@pytest.fixture(autouse=True)
def _clear_brand_env(monkeypatch):
    for var in ("BIMDATA_BRAND_KIT_DIR", "KORHUS_BRAND_KIT_DIR"):
        monkeypatch.delenv(var, raising=False)


def test_wordmark_is_the_documented_fallback():
    assert WORDMARK == "BIMDATA"


def test_env_var_takes_priority(tmp_path, monkeypatch):
    kit = tmp_path / "kit"
    (kit / "assets").mkdir(parents=True)
    monkeypatch.setenv("BIMDATA_BRAND_KIT_DIR", str(kit))
    assert find_brand_kit_dir() == kit


def test_legacy_env_var_still_honoured(tmp_path, monkeypatch):
    kit = tmp_path / "kit"
    (kit / "assets").mkdir(parents=True)
    monkeypatch.setenv("KORHUS_BRAND_KIT_DIR", str(kit))
    assert find_brand_kit_dir() == kit


def test_env_var_pointing_nowhere_is_ignored(tmp_path, monkeypatch):
    monkeypatch.setenv("BIMDATA_BRAND_KIT_DIR", str(tmp_path / "absent"))
    assert find_brand_kit_dir() is None


def test_search_from_changes_the_sibling_root(tmp_path):
    """Sans `search_from`, un module installé en dépendance ne trouve plus rien."""
    logo_dir = tmp_path / "Logo_BIMData"
    logo_dir.mkdir()
    (logo_dir / "logo.png").write_bytes(PNG_BYTES)

    caller = tmp_path / "consumer" / "reporting" / "module.py"
    caller.parent.mkdir(parents=True)
    caller.write_text("", encoding="utf-8")

    assert find_logo("light", search_from=caller) == logo_dir / "logo.png"
    # Un emplacement hors de l'arborescence ne doit rien résoudre.
    outside = tmp_path.parent / "ailleurs" / "mod.py"
    outside.parent.mkdir(parents=True, exist_ok=True)
    outside.write_text("", encoding="utf-8")
    assert find_logo("light", search_from=outside) != logo_dir / "logo.png"


def test_appledouble_file_is_rejected(tmp_path):
    """Un fichier de métadonnées macOS ferait échouer `add_picture` côté Word."""
    logo_dir = tmp_path / "Logo_BIMData"
    logo_dir.mkdir()
    (logo_dir / "._piege.png").write_bytes(APPLEDOUBLE_BYTES)
    caller = tmp_path / "c" / "m.py"
    caller.parent.mkdir(parents=True)
    caller.write_text("", encoding="utf-8")
    assert find_logo("light", search_from=caller) is None


def test_structured_kit_wins_over_loose_logo(tmp_path, monkeypatch):
    kit = tmp_path / "kit"
    (kit / "assets").mkdir(parents=True)
    official = kit / "assets" / "bimdata_logo_white.png"
    official.write_bytes(PNG_BYTES)
    loose = tmp_path / "Logo_BIMData"
    loose.mkdir()
    (loose / "vrac.png").write_bytes(PNG_BYTES)
    monkeypatch.setenv("BIMDATA_BRAND_KIT_DIR", str(kit))

    caller = tmp_path / "c" / "m.py"
    caller.parent.mkdir(parents=True)
    caller.write_text("", encoding="utf-8")
    assert find_logo("light", search_from=caller) == official


def test_unknown_variant_raises():
    with pytest.raises(ValueError, match="Variante logo inconnue"):
        find_logo("nope")


def test_docx_to_pdf_returns_none_without_soffice(tmp_path, monkeypatch):
    monkeypatch.setattr("bim_reporting.pdf._soffice_bin", lambda: None)
    doc = tmp_path / "r.docx"
    doc.write_bytes(b"PK\x03\x04")
    assert docx_to_pdf(doc) is None


def test_docx_to_pdf_returns_none_when_source_missing(tmp_path, monkeypatch):
    monkeypatch.setattr("bim_reporting.pdf._soffice_bin", lambda: "/bin/true")
    assert docx_to_pdf(tmp_path / "absent.docx") is None


def test_canonical_env_var_overrides_binary(tmp_path, monkeypatch):
    from bim_reporting.pdf import _soffice_bin

    fake = tmp_path / "soffice"
    fake.write_text("", encoding="utf-8")
    monkeypatch.setenv("BIM_REPORTING_SOFFICE", str(fake))
    assert _soffice_bin() == str(fake)


def test_legacy_soffice_env_var_still_honoured(tmp_path, monkeypatch):
    from bim_reporting.pdf import _soffice_bin

    fake = tmp_path / "soffice"
    fake.write_text("", encoding="utf-8")
    monkeypatch.delenv("BIM_REPORTING_SOFFICE", raising=False)
    monkeypatch.setenv("AUDIT_BIM_SOFFICE", str(fake))
    assert _soffice_bin() == str(fake)
