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

import base64
import json
import logging
import os
import tempfile

from mcp.server.fastmcp import Context, FastMCP
from mcp.types import (
    BlobResourceContents,
    EmbeddedResource,
    ResourceLink,
    TextContent,
)
from pydantic import Field
from starlette.requests import Request
from starlette.responses import FileResponse, PlainTextResponse

logger = logging.getLogger("excel_mcp")

from . import downloads
from .cleyrop_io import CleyropUploader
from .models import WorkbookSpec
from .renderer import render_workbook
from .storage import (
    EXPORT_DIR,
    build_filename,
    bytes_metadata,
    file_metadata,
    serialize_workbook,
)

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _public_base_url(ctx: Context | None) -> str:
    """Base URL externe pour les liens de téléchargement.

    Priorité : EXCEL_MCP_PUBLIC_URL (recommandé en prod), sinon en-têtes de la
    requête MCP courante (X-Forwarded-*/Host), sinon chaîne vide (lien relatif).
    """
    base = os.environ.get("EXCEL_MCP_PUBLIC_URL", "").strip().rstrip("/")
    if base:
        return base
    try:
        req: Request = ctx.request_context.request  # type: ignore[union-attr]
        host = req.headers.get("x-forwarded-host") or req.headers.get("host")
        proto = req.headers.get("x-forwarded-proto") or req.url.scheme or "https"
        if host:
            return f"{proto}://{host}".rstrip("/")
    except Exception:
        pass
    return ""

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


@mcp.custom_route("/download/{token}", methods=["GET"])
async def download_file(request: Request):
    """Sert un fichier généré (lien de téléchargement cliquable)."""
    token = request.path_params.get("token", "")
    path = downloads.resolve(token)
    if path is None:
        logger.info("download MISS token=%s", token)
        return PlainTextResponse("Fichier introuvable ou expiré.", status_code=404)
    logger.info("download HIT %s", path.name)
    return FileResponse(path, media_type=XLSX_MIME, filename=path.name)


@mcp.resource(
    "excel://download/{token}",
    name="excel-download",
    title="Fichier Excel généré",
    description="Classeur .xlsx généré, lisible via resources/read (sans URL publique).",
    mime_type=XLSX_MIME,
)
def read_download(token: str) -> bytes:
    """Renvoie le binaire d'un fichier généré, par token (lecture MCP)."""
    path = downloads.resolve(token)
    if path is None:
        raise FileNotFoundError(f"Fichier introuvable ou expiré (token={token}).")
    logger.info("resource read %s", path.name)
    return path.read_bytes()


@mcp.tool(structured_output=False)
def generate_excel(
    spec: WorkbookSpec,
    project: str | None = Field(
        None,
        description=(
            "Id ou slug du projet Cleyrop où DÉPOSER le fichier (cf. "
            "cleyrop_list_projects). Nécessite un compte de service avec droits "
            "d'écriture. Si absent, le fichier est renvoyé en TÉLÉCHARGEMENT."
        ),
    ),
    cleyrop_folder: str | None = Field(
        None,
        description="Dossier de destination dans les données de travail (créé si absent). Vide = racine du projet.",
    ),
    user: str | None = Field(
        None, description="Identifiant/email du demandeur, pour le nommage et l'audit."
    ),
    ctx: Context | None = None,
) -> list:
    """Génère un classeur Excel (.xlsx) et le livre à l'utilisateur.

    Le LLM appelant fournit le CONTENU (feuilles, colonnes typées, lignes,
    options comme totaux/graphiques). Le serveur construit le fichier, applique
    le thème, puis le livre :
      - si un projet est ciblé (`project`, ou défaut EXCEL_MCP_DEFAULT_PROJECT /
        CLEYROP_PROJECT_SLUG) : **dépose** le fichier dans les données de travail
        du projet Cleyrop, où l'utilisateur le télécharge via l'UI. Nécessite un
        compte de service avec droits d'écriture (un token personnel est en
        lecture seule).
      - sinon : renvoie un lien de téléchargement HTTP (utile seulement si le
        tool a une URL publique, EXCEL_MCP_PUBLIC_URL) + le blob embarqué.
    """
    workbook = render_workbook(spec)
    slug_source = spec.title or (spec.sheets[0].name if spec.sheets else "export")
    filename = build_filename(spec.doc_type, slug_source, user)
    sheets_recap = ", ".join(f"{s.name} ({len(s.rows)} lignes)" for s in spec.sheets)

    # Projet par défaut (déploiement 100% interne sans URL publique) : on dépose
    # dans les données de travail plutôt que de renvoyer un lien injoignable.
    if not project:
        project = (
            os.environ.get("EXCEL_MCP_DEFAULT_PROJECT")
            or os.environ.get("CLEYROP_PROJECT_SLUG")
            or None
        )
        if project:
            project = project.strip() or None

    # --- Dépôt dans un projet Cleyrop (si demandé ou projet par défaut) ---
    if project:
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
        except Exception as e:  # erreurs SDK / droits / config Cleyrop
            return [
                TextContent(
                    type="text",
                    text=(
                        f"❌ Échec du dépôt dans le projet {project!r} : {e}\n\n"
                        "Rappel : un token personnel Cleyrop est en LECTURE SEULE — "
                        "le dépôt exige un compte de service avec droits d'écriture "
                        "(client_credentials). Tu peux relancer sans `project` pour "
                        "obtenir le fichier en téléchargement, ou lancer "
                        "`cleyrop_diagnose` pour vérifier l'authentification."
                    ),
                )
            ]
        finally:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
        loc = f", dossier '{cleyrop_folder}'" if cleyrop_folder else ""
        return [
            TextContent(
                type="text",
                text=(
                    f"✓ Fichier '{filename}' déposé dans le projet Cleyrop {project!r}{loc}.\n"
                    f"Feuilles : {sheets_recap}. Taille : {meta['size_bytes']} octets. "
                    f"id Cleyrop : {getattr(resp, 'id', '?')}."
                ),
            )
        ]

    # --- Livraison par téléchargement (défaut) ---
    data = serialize_workbook(workbook)
    meta = bytes_metadata(data, filename)

    # 1) Lien HTTP cliquable (fonctionne même si le client n'affiche pas les blobs).
    token = downloads.store_file(data, filename)
    base = _public_base_url(ctx)
    url = f"{base}/download/{token}" if base else f"/download/{token}"

    logger.info("generate_excel download ready: %s -> %s (base=%r)", filename, url, base)

    # URI MCP lisible (resources/read) — fonctionne en interne, sans URL publique.
    mcp_uri = f"excel://download/{token}"

    if base:
        summary_text = (
            "Le fichier Excel est joint comme ressource téléchargeable. "
            "Transmets aussi ce lien direct à l'utilisateur, tel quel :\n\n"
            f"{url}\n\n"
            f"(Fichier : {filename} — feuilles : {sheets_recap})"
        )
    else:
        summary_text = (
            f"Fichier Excel généré : {filename} (feuilles : {sheets_recap}).\n"
            "Il est joint à cette réponse comme RESSOURCE TÉLÉCHARGEABLE "
            f"(uri MCP : {mcp_uri}). Propose à l'utilisateur de l'enregistrer.\n\n"
            "Si ton interface n'affiche pas la pièce jointe, relance "
            "`generate_excel` avec `project` pour déposer le fichier dans un "
            "projet Cleyrop (téléchargeable depuis l'UI Projets)."
        )
    summary = TextContent(type="text", text=summary_text)

    # Canaux : (1) ResourceLink vers la ressource MCP lisible — lecture via la
    # connexion MCP, sans URL publique ; (2) blob embarqué (fallback).
    link = ResourceLink(
        type="resource_link",
        uri=mcp_uri,
        name=filename,
        title="Télécharger le fichier Excel",
        mimeType=XLSX_MIME,
        size=meta["size_bytes"],
    )
    blob = EmbeddedResource(
        type="resource",
        resource=BlobResourceContents(
            uri=mcp_uri,
            mimeType=XLSX_MIME,
            blob=base64.b64encode(data).decode("ascii"),
        ),
    )
    return [summary, link, blob]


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
