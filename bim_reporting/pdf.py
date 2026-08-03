"""Conversion .docx → .pdf **best-effort** (livrables consolidés).

Migré **verbatim** depuis ``audit_bim/reporting/pdf_export.py``, à une exception
documentée : la variable d'environnement d'override.

Utilise LibreOffice headless (``soffice``) s'il est présent sur la machine.
Absent → renvoie ``None`` : le ``.docx`` reste le livrable, **aucun échec dur**.

Override du binaire : ``BIM_REPORTING_SOFFICE`` (canonique) puis
``AUDIT_BIM_SOFFICE`` (historique). Le nom historique porte le vocabulaire d'un
MCP client et n'a rien à faire dans un socle générique, mais le retirer
casserait les déploiements qui le positionnent — il reste donc honoré, en
second. Même idiome que les variables du brand kit.

Aucune dépendance Python : on invoque le binaire système.
"""

from __future__ import annotations

import os
import shutil
import subprocess
from pathlib import Path

#: Variables d'override du binaire LibreOffice, canonique d'abord.
_SOFFICE_ENV_VARS = ("BIM_REPORTING_SOFFICE", "AUDIT_BIM_SOFFICE")

__all__ = ["docx_to_pdf"]


def _soffice_bin() -> str | None:
    for env_var in _SOFFICE_ENV_VARS:
        override = os.getenv(env_var)
        if override and Path(override).exists():
            return override
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    return None


def docx_to_pdf(docx_path: str | Path, *, timeout: int = 120) -> Path | None:
    """Convertit ``docx_path`` en PDF (même dossier). ``None`` si LibreOffice
    est absent ou si la conversion échoue (le .docx reste valide)."""
    docx_path = Path(docx_path)
    soffice = _soffice_bin()
    if soffice is None or not docx_path.is_file():
        return None
    out_dir = docx_path.parent
    try:
        subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(out_dir),
                str(docx_path),
            ],
            check=True,
            capture_output=True,
            timeout=timeout,
        )
    except (subprocess.SubprocessError, OSError):
        return None
    pdf = docx_path.with_suffix(".pdf")
    return pdf if pdf.is_file() else None
