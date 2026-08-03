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

#: Second niveau (v0.2.0) — vocabulaire de DOMAINE, vérifié uniquement sur les
#: chaînes qui peuvent atteindre le document produit.
#:
#: La distinction est nécessaire : les docstrings de provenance citent
#: légitimement « migré depuis audit-bim-i3f » ou « rapport d'audit », et les
#: interdire partout reviendrait à s'interdire de documenter d'où vient le code.
#: Ce qui compte, c'est qu'aucun de ces mots ne soit IMPRIMÉ : un socle qui écrit
#: « conformité » a déjà décidé de quoi parle le document.
FORBIDDEN_IN_OUTPUT_ANY_CASE = ("audit", "maquette", "conformité", "conformite")
FORBIDDEN_IN_OUTPUT_EXACT_CASE = ("DOMAINS",)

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


def _live_string_literals(path: Path) -> list[tuple[int, str]]:
    """Chaînes évaluées d'un module — docstrings exclues.

    Ce sont les seules qui peuvent finir dans un document produit.
    """
    tree = ast.parse(path.read_text(encoding="utf-8"))
    docstrings: set[int] = set()
    for node in ast.walk(tree):
        body = getattr(node, "body", None)
        if isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef)) and body:
            first = body[0]
            if isinstance(first, ast.Expr) and isinstance(first.value, ast.Constant):
                docstrings.add(id(first.value))
    return [
        (node.lineno, node.value)
        for node in ast.walk(tree)
        if isinstance(node, ast.Constant)
        and isinstance(node.value, str)
        and id(node) not in docstrings
    ]


def test_no_domain_vocabulary_reaches_the_output():
    """Aucun mot de domaine dans une chaîne imprimable.

    Le socle rend des blocs ; il ne sait pas ce qu'est un audit, une maquette
    ni un taux de conformité. Un défaut éditorial qui contiendrait ces mots
    imposerait au client le sujet de son propre document.
    """
    offenders: list[str] = []
    for path in _SOURCES:
        for lineno, value in _live_string_literals(path):
            for term in FORBIDDEN_IN_OUTPUT_ANY_CASE:
                if re.search(rf"\b{re.escape(term)}\b", value, re.I):
                    offenders.append(f"{path.name}:{lineno} -> {term!r}")
            for term in FORBIDDEN_IN_OUTPUT_EXACT_CASE:
                if re.search(rf"\b{re.escape(term)}\b", value):
                    offenders.append(f"{path.name}:{lineno} -> {term!r}")
    assert not offenders, f"vocabulaire de domaine dans une chaîne imprimable : {offenders}"


def test_output_vocabulary_guard_is_not_vacuous(tmp_path):
    """Le contrôle doit distinguer docstring et chaîne vive.

    Une docstring citant « rapport d'audit » est légitime ; un défaut de
    paramètre qui vaut « Rapport d'audit » ne l'est pas.
    """
    module = tmp_path / "m.py"
    module.write_text(
        '''"""Docstring citant un rapport d\'audit de maquette."""

LABEL = "Taux de conformité"
''',
        encoding="utf-8",
    )
    lives = _live_string_literals(module)
    values = [v for _, v in lives]
    assert "Taux de conformité" in values, "la chaîne vive doit être vue"
    assert not any("Docstring" in v for v in values), "la docstring doit être ignorée"
