"""Garde-fous de pureté : ce package ne doit connaître aucun client, aucun MCP.

C'est la raison d'être de `bim-reporting`. Sans ces deux tests, le premier
profil servi finit par imposer sa forme à tous les suivants — et on retrouve le
CCH I3F dans le socle censé servir BIM in Motion.
"""

from __future__ import annotations

import ast
import re
from pathlib import Path

PACKAGE_DIR = Path(__file__).resolve().parents[1] / "bim_reporting"

#: Paquets MCP / clients qu'un socle générique ne doit jamais importer.
FORBIDDEN_IMPORT_ROOTS = {
    "audit_bim",
    "audit_bim_i3f",
    "audit_bim_in_motion",
    "bimdata_read",
    "bimdata_write",
    "bim_query",
    "bim_publication",
    "bim_audit_engine",
    "ifc_openshell_mcp",
}

#: Vocabulaire client / chantier / outil tiers interdit dans le code du package.
#: `\bMOA\b` est cherché en respectant la casse pour ne pas heurter des mots
#: français ordinaires ; les autres sont insensibles à la casse.
#: `korhus` n'y figure pas volontairement : c'est une ancienne charte dont les
#: variables d'environnement restent honorées pour compatibilité. L'interdire
#: donnerait un test qui ne passe que par chance de casse.
FORBIDDEN_TERMS_ANY_CASE = ("i3f", "tarare", "dieppe", "0546l", "solibri", "bimcollab")
FORBIDDEN_TERMS_EXACT_CASE = ("CCH", "MOA", "AVP")

_SOURCES = sorted(PACKAGE_DIR.rglob("*.py"))


def test_package_has_sources():
    assert _SOURCES, f"aucun module trouvé sous {PACKAGE_DIR}"


def test_no_mcp_or_client_package_import():
    offenders: list[str] = []
    for path in _SOURCES:
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            roots: list[str] = []
            if isinstance(node, ast.Import):
                roots = [a.name.split(".")[0] for a in node.names]
            elif isinstance(node, ast.ImportFrom) and node.module and node.level == 0:
                roots = [node.module.split(".")[0]]
            for root in roots:
                if root in FORBIDDEN_IMPORT_ROOTS:
                    offenders.append(f"{path.name}:{node.lineno} -> {root}")
    assert not offenders, f"imports interdits dans un socle générique : {offenders}"


def test_no_client_vocabulary_in_sources():
    offenders: list[str] = []
    for path in _SOURCES:
        for lineno, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            for term in FORBIDDEN_TERMS_ANY_CASE:
                if re.search(rf"\b{re.escape(term)}\b", line, re.I):
                    offenders.append(f"{path.name}:{lineno} -> {term!r}")
            for term in FORBIDDEN_TERMS_EXACT_CASE:
                if re.search(rf"\b{re.escape(term)}\b", line):
                    offenders.append(f"{path.name}:{lineno} -> {term!r}")
    assert not offenders, f"vocabulaire client dans le socle générique : {offenders}"


def test_guards_are_not_vacuous(tmp_path):
    """Les deux contrôles ci-dessus doivent savoir échouer.

    Un garde-fou qu'on n'a jamais vu rougir ne prouve rien.
    """
    bad = tmp_path / "bad.py"
    bad.write_text("import audit_bim\n# rapport CCH I3F\n", encoding="utf-8")

    tree = ast.parse(bad.read_text(encoding="utf-8"))
    roots = [
        a.name.split(".")[0] for n in ast.walk(tree) if isinstance(n, ast.Import) for a in n.names
    ]
    assert any(r in FORBIDDEN_IMPORT_ROOTS for r in roots)

    text = bad.read_text(encoding="utf-8")
    assert any(re.search(rf"\b{t}\b", text, re.I) for t in FORBIDDEN_TERMS_ANY_CASE)
    assert any(re.search(rf"\b{t}\b", text) for t in FORBIDDEN_TERMS_EXACT_CASE)
