"""Point d'entrée conteneur (App/Tool Cleyrop) : serveur MCP en transport HTTP.

Le serveur écoute en streamable-http sur MCP_HOST:MCP_PORT (défaut 0.0.0.0:8000)
— l'hôte et le port sont configurés à la construction du serveur (voir
excel_mcp/server.py). L'endpoint MCP est exposé sous /mcp.

Pour un usage local en stdio (client MCP de bureau), utiliser plutôt la
commande `excel-cleyrop-mcp`.
"""

import os

from excel_mcp.server import mcp

if __name__ == "__main__":
    mcp.run(transport=os.environ.get("MCP_TRANSPORT", "streamable-http"))
