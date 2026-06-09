"""Wrapper autour du cleyrop-sdk pour déposer un fichier généré dans les
données de travail d'un projet Cleyrop.

Construction du client alignée sur le pattern de production des projets Cleyrop
(cf. Assistant_Contrat) — important pour deux raisons :

1. **Authentification flexible** : le SDK accepte trois modes. On utilise, dans
   l'ordre de disponibilité :
     - un token pré-obtenu  (CLEYROP_TOKEN) — token de service/personnel : il est
       utilisé tel quel, AUCUN appel de login n'est nécessaire ;
     - sinon le flux client_credentials (CLEYROP_CLIENT_SECRET) — compte de
       service.
   On n'appelle `login_client_credentials()` QUE s'il y a un client_secret ET
   pas de token. (L'ancien code l'appelait toujours -> échec quand aucun secret
   n'était injecté, même si un token était disponible.)

2. **Résolution d'URL en cluster** : depuis un pod hors namespace `cleyrop`, la
   forme courte `.svc` de `ClientConfig.internal()` ne résout pas ; on utilise le
   FQDN `.svc.cluster.local`.

L'import du SDK est paresseux : le serveur peut tourner en mode purement local
(génération + sauvegarde disque) sans que `cleyrop-sdk` soit installé.
"""

from __future__ import annotations

import os
from typing import Optional


def _build_client():
    """Construit un CleyropClient authentifié à partir de l'environnement.

    Reproduit la logique de sélection de configuration utilisée en production
    par les autres tools/apps Cleyrop.
    """
    try:
        from cleyrop import CleyropClient
        from cleyrop.config import ClientConfig
    except ImportError as e:  # pragma: no cover - dépend de l'environnement
        raise RuntimeError(
            "cleyrop-sdk non installé : ajoute 'cleyrop-sdk' aux dépendances "
            "(résolu au build via l'index GitLab privé)."
        ) from e

    client_id = os.getenv("CLEYROP_CLIENT_ID", "cleyrop-cli")
    client_secret = os.getenv("CLEYROP_CLIENT_SECRET")
    token = os.getenv("CLEYROP_TOKEN")
    api_url = os.getenv("CLEYROP_API_URL")
    keycloak_url = os.getenv("CLEYROP_KEYCLOAK_URL")
    domain = os.getenv("CLEYROP_DOMAIN")

    if api_url and keycloak_url:
        # Mode override explicite (API/Keycloak fournis directement).
        cfg = ClientConfig(
            api_base_url=api_url,
            keycloak_url=keycloak_url,
            client_id=client_id,
            client_secret=client_secret,
            token=token,
            verify_ssl=False,
        )
    elif domain:
        # Mode externe via ingress (CLEYROP_DOMAIN) — lu par from_env().
        cfg = ClientConfig.from_env()
    else:
        # Mode in-cluster : FQDN `.svc.cluster.local` (la forme courte `.svc`
        # de ClientConfig.internal() ne résout pas depuis un pod hors namespace
        # cleyrop).
        namespace = os.getenv("CLEYROP_NAMESPACE", "cleyrop")
        cfg = ClientConfig(
            api_base_url=f"http://apisix-gateway.{namespace}.svc.cluster.local:80",
            keycloak_url=f"http://keycloak-service.{namespace}.svc.cluster.local:8080",
            client_id=client_id,
            client_secret=client_secret,
            token=token,
            verify_ssl=False,
        )

    client = CleyropClient(cfg)

    # Auth : token pré-obtenu -> utilisé tel quel (rien à faire) ;
    # sinon client_credentials si un secret est disponible.
    if cfg.token:
        pass  # le client applique déjà le token (Authorization: Bearer ...)
    elif cfg.client_secret:
        client.login_client_credentials()
    else:
        raise RuntimeError(
            "Authentification Cleyrop indisponible : ni CLEYROP_TOKEN (token de "
            "service/personnel) ni CLEYROP_CLIENT_SECRET (flux client_credentials) "
            "ne sont présents dans l'environnement. Renseigne l'un des deux dans "
            "la configuration du Tool (voir .env.example)."
        )
    return client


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
            return proj.id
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
                parent_id = folder.id
        return parent_id

    def _find_child_folder(
        self, project_id: str, parent_id: Optional[str], name: str
    ) -> Optional[str]:
        from cleyrop.models import FolderResponse

        for item in self._client.iter_project_contents(project_id, folder_id=parent_id):
            if isinstance(item, FolderResponse) and item.name == name:
                return item.id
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
        return self._client.list_projects()
