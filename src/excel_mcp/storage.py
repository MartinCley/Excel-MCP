"""Nommage et stockage local des fichiers générés.

Cible Cleyrop : le fichier est déposé dans les **données de travail** d'un projet
via le cleyrop-sdk (voir :mod:`excel_mcp.cleyrop_io`). Le stockage local reste
disponible comme fallback de test (mode stdio sans projet Cleyrop).

Convention de nommage préconisée : ``{timestamp}_{user}_{type}_{slug}.{ext}``.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import io
import os
import re
import unicodedata
from pathlib import Path

from openpyxl import Workbook

# Répertoire d'export local (fallback hors Cleyrop).
EXPORT_DIR = Path(
    os.environ.get("EXCEL_MCP_EXPORT_DIR", Path.home() / ".excel-mcp" / "exports")
)


def _slugify(text: str, max_len: int = 40) -> str:
    """Translittère et nettoie une chaîne pour un nom de fichier sûr."""
    text = unicodedata.normalize("NFKD", text or "").encode("ascii", "ignore").decode()
    text = re.sub(r"[^\w\s-]", "", text).strip().lower()
    text = re.sub(r"[\s_-]+", "-", text)
    return (text[:max_len].strip("-")) or "document"


def build_filename(doc_type: str, slug_source: str, user: str | None, ext: str = "xlsx") -> str:
    timestamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    user_part = _slugify(user.split("@")[0], 24) if user else "anon"
    return f"{timestamp}_{user_part}_{_slugify(doc_type, 20)}_{_slugify(slug_source)}.{ext}"


def serialize_workbook(wb: Workbook) -> bytes:
    """Sérialise le classeur en mémoire (pas d'écriture disque)."""
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def bytes_metadata(data: bytes, filename: str) -> dict:
    """Métadonnées d'un contenu binaire en mémoire : taille, checksum, date."""
    return {
        "filename": filename,
        "size_bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
        "created_at": dt.datetime.now().isoformat(timespec="seconds"),
    }


def file_metadata(path: str | Path) -> dict:
    """Métadonnées d'un fichier sur disque : taille, checksum, date."""
    p = Path(path)
    data = p.read_bytes()
    return {
        "filename": p.name,
        "size_bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
        "created_at": dt.datetime.now().isoformat(timespec="seconds"),
    }


def save_workbook(
    wb: Workbook, doc_type: str, slug_source: str, user: str | None = None
) -> dict:
    """Sauvegarde le classeur en local et renvoie ses métadonnées (fallback)."""
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    filename = build_filename(doc_type, slug_source, user)
    path = EXPORT_DIR / filename
    wb.save(path)
    meta = file_metadata(path)
    meta["path"] = str(path)
    return meta
