# Image du serveur MCP "Génération Excel -> données de travail Cleyrop".
# Build via La Fabrique (kaniko) : aligné sur la convention des tools MCP Cleyrop.
#
# Le serveur tourne en transport HTTP (streamable-http) sur le port MCP_PORT
# (défaut 8000), endpoint /mcp.
#
# cleyrop-sdk vient d'un registre PyPI GitLab privé : il est résolu par uv via
# l'index `cleyrop-sdk-gitlab` déclaré dans pyproject.toml, en s'authentifiant
# avec les variables UV_INDEX_CLEYROP_SDK_GITLAB_USERNAME / _PASSWORD injectées
# par l'environnement de build Cleyrop.

FROM astral/uv:python3.12-trixie-slim

# Paquets apt nécessaires
RUN apt-get update -y && \
    apt-get install -y --no-install-recommends git && \
    rm -rf /var/lib/apt/lists/*

# Dépendances
WORKDIR /app
ADD . /app/
RUN uv sync
RUN chmod -R a+w /app/

# Port du serveur MCP (configurable via MCP_PORT)
EXPOSE 8000

# Exécution
ENTRYPOINT ["uv", "run"]
CMD ["python", "main.py"]
