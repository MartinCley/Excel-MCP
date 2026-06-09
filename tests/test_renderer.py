"""Tests du moteur de rendu : on génère, on relit, on vérifie le contenu et les styles.

C'est l'amorce des « tests de non-régression » évoqués dans la note : on contrôle
que la spec se traduit fidèlement en cellules/formats/formules.
"""

from __future__ import annotations

import datetime as dt
import json
from pathlib import Path

from openpyxl import load_workbook

from excel_mcp.models import WorkbookSpec
from excel_mcp.renderer import render_workbook
from excel_mcp.storage import save_workbook


def _example_spec() -> WorkbookSpec:
    raw = json.loads((Path(__file__).parents[1] / "examples" / "example_spec.json").read_text())
    return WorkbookSpec.model_validate(raw)


def test_example_renders_with_expected_content(tmp_path, monkeypatch):
    spec = _example_spec()
    wb = render_workbook(spec)
    out = tmp_path / "out.xlsx"
    wb.save(out)

    wb2 = load_workbook(out)
    ws = wb2["Ventes par région"]

    # Titre fusionné en A1.
    assert ws["A1"].value == "Rapport de ventes T1 2026" or ws["A1"].value.startswith("Ventes")

    # Entête présente (ligne 3 car titre + ligne vide).
    headers = [c.value for c in ws[3]]
    assert "Région" in headers and "CA HT" in headers

    # Une date a bien été convertie en objet date.
    date_col = headers.index("Dernière vente") + 1
    val = ws.cell(row=4, column=date_col).value
    assert isinstance(val, (dt.date, dt.datetime))

    # La ligne de totaux contient une formule SUM.
    found_sum = any(
        isinstance(cell.value, str) and cell.value.startswith("=SUM(")
        for row in ws.iter_rows()
        for cell in row
    )
    assert found_sum


def test_currency_format_applied(tmp_path):
    spec = _example_spec()
    wb = render_workbook(spec)
    out = tmp_path / "out.xlsx"
    wb.save(out)
    ws = load_workbook(out)["Ventes par région"]
    headers = [c.value for c in ws[3]]
    ca_col = headers.index("CA HT") + 1
    assert "€" in ws.cell(row=4, column=ca_col).number_format


def test_download_path_returns_xlsx_blob():
    """Sans `project`, generate_excel renvoie un blob xlsx téléchargeable."""
    import asyncio
    import base64
    import io

    from openpyxl import load_workbook

    from excel_mcp.server import mcp

    spec = json.loads(
        (Path(__file__).parents[1] / "examples" / "example_spec.json").read_text()
    )

    async def call():
        res = await mcp.call_tool("generate_excel", {"spec": spec})
        return res[0] if isinstance(res, tuple) else res

    content = asyncio.run(call())
    kinds = [getattr(b, "type", None) for b in content]
    assert "text" in kinds and "resource" in kinds

    emb = next(b for b in content if getattr(b, "type", None) == "resource")
    assert emb.resource.mimeType == (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    data = base64.b64decode(emb.resource.blob)
    wb = load_workbook(io.BytesIO(data))  # le blob est un vrai classeur
    assert wb.active.title == "Ventes par région"


def test_mcp_readable_resource(tmp_path, monkeypatch):
    """generate_excel expose le fichier via une ressource MCP lisible (sans URL)."""
    monkeypatch.setenv("EXCEL_MCP_DOWNLOAD_DIR", str(tmp_path))
    monkeypatch.delenv("EXCEL_MCP_DEFAULT_PROJECT", raising=False)
    monkeypatch.delenv("CLEYROP_PROJECT_SLUG", raising=False)
    import asyncio
    import base64
    import io
    import importlib

    import excel_mcp.downloads as downloads

    importlib.reload(downloads)

    from openpyxl import load_workbook

    from excel_mcp.server import mcp

    spec = json.loads(
        (Path(__file__).parents[1] / "examples" / "example_spec.json").read_text()
    )

    async def run():
        content = await mcp.call_tool("generate_excel", {"spec": spec})
        content = content[0] if isinstance(content, tuple) else content
        link = next(b for b in content if getattr(b, "type", None) == "resource_link")
        uri = str(link.uri)
        assert uri.startswith("excel://download/")
        rc = list(await mcp.read_resource(uri))[0]
        data = rc.content if isinstance(rc.content, (bytes, bytearray)) else base64.b64decode(rc.content)
        return data

    data = asyncio.run(run())
    assert load_workbook(io.BytesIO(data)).active.title == "Ventes par région"
    importlib.reload(downloads)


def test_download_http_route(tmp_path, monkeypatch):
    """La route /download/{token} sert le fichier en pièce jointe."""
    monkeypatch.setenv("EXCEL_MCP_DOWNLOAD_DIR", str(tmp_path))
    import importlib

    import excel_mcp.downloads as downloads

    importlib.reload(downloads)

    from starlette.testclient import TestClient

    from excel_mcp.renderer import render_workbook
    from excel_mcp.server import mcp
    from excel_mcp.storage import serialize_workbook

    spec = WorkbookSpec.model_validate(
        json.loads((Path(__file__).parents[1] / "examples" / "example_spec.json").read_text())
    )
    data = serialize_workbook(render_workbook(spec))
    token = downloads.store_file(data, "rapport.xlsx")

    client = TestClient(mcp.streamable_http_app())
    r = client.get(f"/download/{token}")
    assert r.status_code == 200
    assert "spreadsheetml" in r.headers["content-type"]
    assert 'filename="rapport.xlsx"' in r.headers["content-disposition"]
    assert r.content == data
    assert client.get("/download/inconnu").status_code == 404

    importlib.reload(downloads)


def test_save_workbook_naming_convention(tmp_path, monkeypatch):
    monkeypatch.setenv("EXCEL_MCP_EXPORT_DIR", str(tmp_path))
    # Recharger le module storage pour prendre en compte la variable d'env.
    import importlib

    import excel_mcp.storage as storage

    importlib.reload(storage)

    spec = _example_spec()
    wb = render_workbook(spec)
    meta = storage.save_workbook(wb, spec.doc_type, spec.title, "martin.hamelle@cleyrop.com")

    assert meta["filename"].endswith(".xlsx")
    assert "martinhamelle" in meta["filename"]  # le point est retiré par le slug
    assert "rapport" in meta["filename"]
    assert len(meta["sha256"]) == 64
    assert Path(meta["path"]).exists()

    importlib.reload(storage)  # restaure l'état par défaut
