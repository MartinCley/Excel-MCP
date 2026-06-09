"""Serveur MCP : génère un fichier Excel (.xlsx) à partir d'une demande
structurée et le dépose dans les données de travail d'un projet Cleyrop.

Principe (cf. note « Génération de documents ») : le LLM produit le CONTENU
structuré (:class:`WorkbookSpec`), le serveur applique la MISE EN FORME (thème,
styles, totaux, graphiques) puis dépose le binaire côté Cleyrop via le SDK.

Tools exposés :
  - generate_excel       : génère le .xlsx et le dépose dans un projet Cleyrop
  - cleyrop_list_projects: retrouve l'id/slug d'un projet Cleyrop
  - get_excel_schema     : JSON Schema de la spécification attendue

Transport : streamable-http en conteneur (main.py), stdio en local
(commande `excel-cleyrop-mcp`).
"""

from __future__ import annotations

import json
import os
import tempfile

from mcp.server.fastmcp import FastMCP
from pydantic import Field

from .cleyrop_io import CleyropUploader
from .models import WorkbookSpec
from .renderer import render_workbook
from .storage import EXPORT_DIR, build_filename, file_metadata, save_workbook

mcp = FastMCP(
    "excel-cleyrop",
    host=os.environ.get("MCP_HOST", "0.0.0.0"),
    port=int(os.environ.get("MCP_PORT", "8000")),
    instructions=(
        "Génère des fichiers Excel (.xlsx) mis en forme à partir d'une demande "
        "utilisateur et les dépose dans les données de travail d'un projet "
        "Cleyrop. Principe : tu produis le CONTENU structuré (feuilles, colonnes "
        "typées, lignes), le serveur applique la MISE EN FORME et l'upload. "
        "Étapes : (1) déduis la structure du tableau depuis la demande, (2) type "
        "chaque colonne (text/number/currency/percent/date...), (3) récupère le "
        "projet de destination via cleyrop_list_projects, (4) appelle "
        "generate_excel avec ce projet. Utilise get_excel_schema en cas de doute."
    ),
)


@mcp.tool()
def generate_excel(
    spec: WorkbookSpec,
    project: str | None = Field(
        None,
        description=(
            "Id ou slug du projet Cleyrop de destination (cf. cleyrop_list_projects). "
            "Si absent, le fichier est sauvegardé localement (mode test)."
        ),
    ),
    cleyrop_folder: str | None = Field(
        None,
        description="Dossier de destination dans les données de travail (créé si absent). Vide = racine du projet.",
    ),
    user: str | None = Field(
        None, description="Identifiant/email du demandeur, pour le nommage et l'audit."
    ),
) -> dict:
    """Génère un classeur Excel (.xlsx) et le dépose dans un projet Cleyrop.

    Le LLM appelant fournit le CONTENU (feuilles, colonnes typées, lignes,
    options comme totaux/graphiques). Le serveur construit le fichier, applique
    le thème, puis :
      - si `project` est fourni : dépose le fichier dans les données de travail
        du projet Cleyrop (via cleyrop-sdk) et renvoie l'id du fichier déposé ;
      - sinon : sauvegarde le fichier localement (fallback de test).

    Retourne les métadonnées du fichier (nom, taille, sha256) et sa destination.
    """
    workbook = render_workbook(spec)
    slug_source = spec.title or (spec.sheets[0].name if spec.sheets else "export")

    sheets_info = [
        {"name": s.name, "rows": len(s.rows), "columns": len(s.columns)}
        for s in spec.sheets
    ]

    # --- Mode local (fallback de test, sans projet Cleyrop) ---
    if not project:
        meta = save_workbook(workbook, spec.doc_type, slug_source, user)
        meta.update(
            destination="local",
            sheets=sheets_info,
            theme=spec.theme,
            message=(
                f"Fichier Excel généré localement : {meta['filename']} "
                f"({len(spec.sheets)} feuille(s), {meta['size_bytes']} octets). "
                "Fournis `project` pour le déposer dans un projet Cleyrop."
            ),
        )
        return meta

    # --- Mode Cleyrop : génération en fichier temporaire puis upload ---
    filename = build_filename(spec.doc_type, slug_source, user)
    tmp_path = os.path.join(tempfile.gettempdir(), filename)
    try:
        workbook.save(tmp_path)
        meta = file_metadata(tmp_path)
        with CleyropUploader() as up:
            project_id = up.resolve_project_id(project)
            folder_id = up.ensure_folder(project_id, cleyrop_folder)
            resp = up.upload(
                tmp_path, project_id=project_id, folder_id=folder_id, filename=filename
            )
    except Exception as e:  # erreurs SDK / config Cleyrop
        return {"error": f"Échec du dépôt dans le projet Cleyrop : {e}"}
    finally:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass

    meta.update(
        destination="cleyrop",
        project=project,
        project_id=project_id,
        cleyrop_folder=cleyrop_folder,
        cleyrop_file_id=getattr(resp, "id", None),
        sheets=sheets_info,
        theme=spec.theme,
        message=(
            f"Fichier Excel '{filename}' déposé dans le projet Cleyrop {project!r} "
            f"({len(spec.sheets)} feuille(s), {meta['size_bytes']} octets)"
            + (f", dossier '{cleyrop_folder}'." if cleyrop_folder else ".")
        ),
    )
    return meta


@mcp.tool()
def cleyrop_list_projects() -> str:
    """Liste les projets Cleyrop accessibles (id, nom, slug).

    Utile pour récupérer l'id ou le slug à passer comme paramètre `project`
    de `generate_excel`.
    """
    try:
        with CleyropUploader() as up:
            projects = up.list_projects()
    except Exception as e:
        return f"Erreur côté Cleyrop : {e}"
    if not projects:
        return "Aucun projet Cleyrop accessible."
    lines = [f"{len(projects)} projet(s) :"]
    for p in projects:
        slug = getattr(p, "slug", "")
        lines.append(
            f"- {getattr(p, 'name', '?')}  (id={p.id}{', slug=' + slug if slug else ''})"
        )
    return "\n".join(lines)


@mcp.tool()
def cleyrop_diagnose() -> dict:
    """Diagnostique la connexion Cleyrop (auth + accès API), sans exposer de secret.

    À utiliser quand un dépôt échoue. Renvoie le mode d'URL et d'auth réellement
    vus par le serveur (token présent ? longueur ? secret ?), l'URL d'API
    résolue, et le résultat d'un appel réel `me()` qui distingue : token absent
    (variable non injectée -> redéployer), token invalide (401), réseau
    injoignable, ou OK avec l'identité authentifiée.
    """
    from .cleyrop_io import auth_diagnostics

    try:
        return auth_diagnostics(live=True)
    except Exception as e:  # ex: cleyrop-sdk non installé
        return {"ok": False, "error": f"{type(e).__name__}: {e}"}


@mcp.tool()
def get_excel_schema() -> str:
    """Retourne le JSON Schema complet de la spécification attendue par generate_excel.

    Décrit feuilles, colonnes, types, formats de nombre, totaux, graphiques et
    mise en forme conditionnelle.
    """
    return json.dumps(WorkbookSpec.model_json_schema(), ensure_ascii=False, indent=2)


@mcp.resource("excel://exports")
def list_exports() -> str:
    """Liste les fichiers Excel générés localement (mode test)."""
    if not EXPORT_DIR.exists():
        return "Aucun export local."
    files = sorted(EXPORT_DIR.glob("*.xlsx"), reverse=True)
    if not files:
        return "Aucun export local."
    lines = [f"{f.name}\t{f.stat().st_size} octets" for f in files]
    return f"Répertoire : {EXPORT_DIR}\n" + "\n".join(lines)


def main() -> None:
    """Point d'entrée console (transport stdio, usage local)."""
    mcp.run()


if __name__ == "__main__":
    main()
