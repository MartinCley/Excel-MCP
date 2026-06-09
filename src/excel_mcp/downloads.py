"""Stockage éphémère des fichiers générés + résolution d'URL de téléchargement.

Le client MCP « Le Druide » ne rend pas les ressources binaires embarquées : on
expose donc le fichier via une vraie route HTTP (`/download/{token}`) et on
renvoie un lien cliquable. Les fichiers vivent dans un répertoire du pod, avec un
token non devinable et un TTL (purge best-effort).
"""

from __future__ import annotations

import os
import secrets
import time
from pathlib import Path
from typing import Optional

# Répertoire de service des téléchargements (dans le pod).
DOWNLOAD_DIR = Path(
    os.environ.get("EXCEL_MCP_DOWNLOAD_DIR", Path(os.environ.get("TMPDIR", "/tmp")) / "excel-mcp-downloads")
)

# Durée de vie d'un fichier téléchargeable (secondes). 0/absent => 24h.
TTL_SECONDS = int(os.environ.get("EXCEL_MCP_DOWNLOAD_TTL", "86400"))


def _prune() -> None:
    """Supprime (best-effort) les fichiers expirés."""
    if not DOWNLOAD_DIR.exists():
        return
    now = time.time()
    for token_dir in DOWNLOAD_DIR.iterdir():
        try:
            if not token_dir.is_dir():
                continue
            age = now - token_dir.stat().st_mtime
            if age > TTL_SECONDS:
                for f in token_dir.iterdir():
                    f.unlink(missing_ok=True)
                token_dir.rmdir()
        except OSError:
            pass


def store_file(data: bytes, filename: str) -> str:
    """Écrit le contenu sous un token aléatoire et renvoie ce token.

    Le nom de fichier d'origine est préservé (sous-dossier par token) pour le
    Content-Disposition lors du téléchargement.
    """
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    _prune()
    token = secrets.token_urlsafe(16)
    target_dir = DOWNLOAD_DIR / token
    target_dir.mkdir(parents=True, exist_ok=True)
    (target_dir / filename).write_bytes(data)
    return token


def resolve(token: str) -> Optional[Path]:
    """Renvoie le chemin du fichier pour un token, ou None si absent/expiré."""
    # Token alphanum/urlsafe uniquement -> pas de traversée de chemin.
    if not token or "/" in token or "\\" in token or token in (".", ".."):
        return None
    target_dir = DOWNLOAD_DIR / token
    if not target_dir.is_dir():
        return None
    files = [f for f in target_dir.iterdir() if f.is_file()]
    return files[0] if files else None
