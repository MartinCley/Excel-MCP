"""Wrapper autour du cleyrop-sdk pour déposer un fichier généré dans les
données de travail d'un projet Cleyrop.

Construction du client alignée sur le pattern de production des projets Cleyrop
(cf. Assistant_Contrat) — important pour deux raisons :

1. **Authentification flexible** : le SDK accepte trois modes. Priorité, pensée
   pour un Tool déployé sur La Fabrique :
     - **compte de service** (CLEYROP_CLIENT_ID + CLEYROP_CLIENT_SECRET) via le
       flux client_credentials — c'est l'identité injectée par La Fabrique, elle
       est PRIORITAIRE quand elle est présente ;
     - sinon, un token pré-obtenu (CLEYROP_TOKEN) — token de service/personnel,
       utilisé tel quel (Bearer), sans login.
   Cette priorité évite qu'un CLEYROP_TOKEN résiduel (ou invalide) ne masque les
   client_credentials injectés par la plateforme.

2. **Résolution d'URL en cluster** : depuis un pod hors namespace `cleyrop`, la
   forme courte `.svc` de `ClientConfig.internal()` ne résout pas ; on utilise le
   FQDN `.svc.cluster.local`.

L'import du SDK est paresseux : le serveur peut tourner en mode purement local
(génération + sauvegarde disque) sans que `cleyrop-sdk` soit installé.
"""

from __future__ import annotations

import os
from typing import Optional


def _env(name: str) -> Optional[str]:
    """Lit une variable d'env en ignorant les espaces/retours-ligne parasites."""
    v = os.environ.get(name)
    return v.strip() if v else None


def _resolve_config():
    """Construit la ClientConfig selon l'environnement (sans authentifier).

    Renvoie (cfg, info) où `info` décrit le mode retenu (pour le diagnostic),
    sans jamais exposer de secret.
    """
    from cleyrop.config import ClientConfig

    client_id = _env("CLEYROP_CLIENT_ID") or "cleyrop-cli"
    client_secret = _env("CLEYROP_CLIENT_SECRET")
    token = _env("CLEYROP_TOKEN")
    api_url = _env("CLEYROP_API_URL")
    keycloak_url = _env("CLEYROP_KEYCLOAK_URL")
    domain = _env("CLEYROP_DOMAIN")
    namespace = _env("CLEYROP_NAMESPACE") or "cleyrop"

    if api_url and keycloak_url:
        url_mode = "override"
        cfg = ClientConfig(
            api_base_url=api_url,
            keycloak_url=keycloak_url,
            client_id=client_id,
            client_secret=client_secret,
            token=token,
            verify_ssl=False,
        )
    elif domain:
        url_mode = "external"
        cfg = ClientConfig.from_env()
    else:
        url_mode = "in-cluster"
        cfg = ClientConfig(
            api_base_url=f"http://apisix-gateway.{namespace}.svc.cluster.local:80",
            keycloak_url=f"http://keycloak-service.{namespace}.svc.cluster.local:8080",
            client_id=client_id,
            client_secret=client_secret,
            token=token,
            verify_ssl=False,
        )

    auth_mode = (
        "client_credentials" if cfg.client_secret else ("token" if cfg.token else "none")
    )
    info = {
        "url_mode": url_mode,
        "auth_mode": auth_mode,
        "api_base_url": cfg.api_base_url,
        "keycloak_url": cfg.keycloak_url,
        "client_id": cfg.client_id,
        "token_present": bool(cfg.token),
        "token_length": len(cfg.token) if cfg.token else 0,
        "client_secret_present": bool(cfg.client_secret),
    }
    return cfg, info


def _build_client():
    """Construit un CleyropClient authentifié à partir de l'environnement."""
    try:
        from cleyrop import CleyropClient
    except ImportError as e:  # pragma: no cover - dépend de l'environnement
        raise RuntimeError(
            "cleyrop-sdk non installé : ajoute 'cleyrop-sdk' aux dépendances "
            "(résolu au build via l'index GitLab privé)."
        ) from e

    cfg, _info = _resolve_config()
    client = CleyropClient(cfg)

    # Priorité au compte de service (identité injectée par La Fabrique) ; le
    # login_client_credentials() écrase un éventuel token résiduel. À défaut, on
    # utilise le token pré-obtenu tel quel (déjà appliqué par le client).
    if cfg.client_secret:
        client.login_client_credentials()
    elif cfg.token:
        pass  # le client applique déjà le token (Authorization: Bearer ...)
    else:
        raise RuntimeError(
            "Authentification Cleyrop indisponible : ni CLEYROP_TOKEN (token de "
            "service/personnel) ni CLEYROP_CLIENT_SECRET (flux client_credentials) "
            "ne sont présents dans l'environnement du serveur. Renseigne l'une des "
            "deux variables dans la configuration du Tool, PUIS REDÉPLOIE l'instance "
            "(une variable ajoutée après le démarrage du pod n'est pas injectée tant "
            "qu'on n'a pas redéployé)."
        )
    return client


def auth_diagnostics(live: bool = True) -> dict:
    """Diagnostic d'authentification, sans exposer de secret.

    Renvoie le mode d'URL/auth résolu et, si `live`, le résultat d'un appel réel
    (`me()`) qui distingue clairement : token absent / token invalide (401) /
    réseau injoignable / OK.
    """
    try:
        cfg, info = _resolve_config()
    except Exception as e:  # SDK absent, etc.
        return {"ok": False, "stage": "config", "error": f"{type(e).__name__}: {e}"}

    result = dict(info)
    if not live:
        return result

    from cleyrop import CleyropClient

    if not (cfg.token or cfg.client_secret):
        result.update(
            ok=False,
            stage="auth",
            error=(
                "Aucun mode d'auth disponible (ni CLEYROP_TOKEN ni "
                "CLEYROP_CLIENT_SECRET vus par le process). Si la variable est "
                "pourtant configurée dans l'UI : REDÉPLOIE l'instance."
            ),
        )
        return result

    client = None
    try:
        client = CleyropClient(cfg)
        if cfg.client_secret:
            client.login_client_credentials()
        me = client.me()
        result.update(
            ok=True,
            stage="me",
            identity=getattr(me, "preferred_username", None)
            or getattr(me, "username", None)
            or getattr(me, "email", None)
            or getattr(me, "id", None),
        )
    except Exception as e:
        result.update(ok=False, stage="me", error=f"{type(e).__name__}: {e}")
    finally:
        if client is not None:
            try:
                client.close()
            except Exception:
                pass
    return result


class CleyropUploader:
    def __init__(self) -> None:
        self._client = _build_client()

    def close(self) -> None:
        close = getattr(self._client, "close", None)
        if callable(close):
            close()

    def __enter__(self) -> "CleyropUploader":
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    def resolve_project_id(self, project: str) -> str:
        """Accepte soit un id de projet, soit un slug, et renvoie l'id."""
        project = project.strip()
        # On tente d'abord la résolution par slug ; sinon on suppose un id.
        try:
            proj = self._client.get_project_by_slug(project)
            return str(proj.id)
        except Exception:
            return project

    def ensure_folder(
        self, project_id: str, folder_path: Optional[str]
    ) -> Optional[str]:
        """Crée si besoin l'arborescence de dossiers et renvoie l'id du dossier
        cible (ou None pour la racine du projet)."""
        if not folder_path:
            return None
        parent_id: Optional[str] = None
        for part in [p for p in folder_path.strip("/").split("/") if p]:
            existing = self._find_child_folder(project_id, parent_id, part)
            if existing is not None:
                parent_id = existing
            else:
                folder = self._client.create_folder(
                    part, project_id=project_id, parent_id=parent_id
                )
                parent_id = str(folder.id)
        return parent_id

    def _find_child_folder(
        self, project_id: str, parent_id: Optional[str], name: str
    ) -> Optional[str]:
        from cleyrop.models import FolderResponse

        for item in self._client.iter_project_contents(project_id, folder_id=parent_id):
            if isinstance(item, FolderResponse) and item.name == name:
                return str(item.id)
        return None

    def upload(
        self,
        source_path: str,
        project_id: str,
        folder_id: Optional[str] = None,
        filename: Optional[str] = None,
    ):
        return self._client.upload_file(
            source_path,
            project_id=project_id,
            folder_id=folder_id,
            filename=filename,
        )

    def list_projects(self) -> list:
        # list_projects() renvoie un ProjectListResponse paginé -> .items
        return self._client.list_projects().items
