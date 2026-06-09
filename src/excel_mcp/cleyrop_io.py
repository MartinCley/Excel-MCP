"""Wrapper autour du cleyrop-sdk pour déposer un fichier généré dans les
données de travail d'un projet Cleyrop.

Authentification par client credentials (variables d'environnement injectées,
comme pour une App / un Dataflow Cleyrop).

L'import du SDK est paresseux : le serveur peut tourner en mode purement local
(génération + sauvegarde disque) sans que `cleyrop-sdk` soit installé.
"""

from __future__ import annotations

from typing import Optional


class CleyropUploader:
    def __init__(self) -> None:
        # Import différé : n'exige `cleyrop-sdk` que lorsqu'on dépose réellement.
        from cleyrop import CleyropClient, ClientConfig

        self._client = CleyropClient(ClientConfig.from_env())
        self._client.login_client_credentials()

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
