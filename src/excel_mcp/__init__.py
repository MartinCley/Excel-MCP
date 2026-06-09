"""MCP server : génération de fichiers Excel (XLSX) -> données de travail Cleyrop.

Principe directeur (cf. note « Génération de documents ») : le LLM produit du
*contenu structuré* (un :class:`~excel_mcp.models.WorkbookSpec`), un *moteur de
rendu* distinct (:mod:`excel_mcp.renderer`) applique la mise en forme depuis un
thème, puis le fichier est déposé dans un projet Cleyrop via le cleyrop-sdk
(:mod:`excel_mcp.cleyrop_io`).
"""

__version__ = "0.1.0"
