"""Schéma du contenu structuré attendu par le moteur de rendu.

Ces modèles Pydantic décrivent *quoi* mettre dans le classeur, jamais *comment*
le styliser (couleurs, polices) — la mise en forme vit dans :mod:`excel_mcp.themes`.
C'est l'application directe du principe « séparer contenu et mise en forme ».
"""

from __future__ import annotations

from enum import Enum
from typing import Any, Literal

from pydantic import BaseModel, Field, field_validator


class ColumnType(str, Enum):
    """Type logique d'une colonne — pilote le format de nombre par défaut."""

    text = "text"
    number = "number"
    integer = "integer"
    currency = "currency"
    percent = "percent"
    date = "date"
    datetime = "datetime"


# Formats de nombre Excel par défaut selon le type logique de la colonne.
# Surchargeable par colonne via ``ColumnSpec.number_format``.
DEFAULT_NUMBER_FORMATS: dict[ColumnType, str | None] = {
    ColumnType.text: None,
    ColumnType.number: "#,##0.00",
    ColumnType.integer: "#,##0",
    ColumnType.currency: "#,##0.00\\ €",  # 1 234,56 €
    ColumnType.percent: "0.0%",
    ColumnType.date: "dd/mm/yyyy",
    ColumnType.datetime: "dd/mm/yyyy hh:mm",
}


class ColumnSpec(BaseModel):
    """Définition d'une colonne : entête, clé d'accès aux données, format."""

    header: str = Field(..., description="Libellé affiché dans la ligne d'entête.")
    key: str | None = Field(
        None,
        description=(
            "Clé utilisée pour lire la valeur dans les lignes fournies sous forme "
            "d'objets (dict). Si absente, on retombe sur 'header'. Ignorée pour les "
            "lignes fournies sous forme de listes."
        ),
    )
    type: ColumnType = Field(ColumnType.text, description="Type logique de la colonne.")
    number_format: str | None = Field(
        None,
        description=(
            "Format de nombre Excel explicite (ex: '#,##0.00', '0%', "
            "'#,##0\\ €'). Surcharge le format par défaut du type."
        ),
    )
    width: float | None = Field(
        None, description="Largeur de colonne en caractères. Auto-ajustée si absente."
    )
    total: Literal["sum", "avg", "count", "min", "max"] | None = Field(
        None,
        description="Agrégat à calculer dans la ligne de totaux (si totals_row=true).",
    )

    @property
    def effective_key(self) -> str:
        return self.key or self.header

    @property
    def effective_format(self) -> str | None:
        return self.number_format or DEFAULT_NUMBER_FORMATS.get(self.type)


class ChartSpec(BaseModel):
    """Graphique natif Excel ancré dans la feuille."""

    type: Literal["bar", "line", "pie"] = "bar"
    title: str | None = None
    category_column: str = Field(
        ..., description="Header ou key de la colonne servant d'axe des catégories."
    )
    value_columns: list[str] = Field(
        ..., description="Headers ou keys des colonnes de valeurs (séries)."
    )
    anchor: str = Field(
        "auto",
        description="Cellule d'ancrage (ex: 'H2'). 'auto' = placé à droite du tableau.",
    )


class ConditionalFormatSpec(BaseModel):
    """Règle de mise en forme conditionnelle simple sur une colonne."""

    column: str = Field(..., description="Header ou key de la colonne ciblée.")
    rule: Literal["color_scale", "data_bar", "greater_than", "less_than"] = "color_scale"
    threshold: float | None = Field(
        None, description="Seuil pour greater_than / less_than."
    )


class SheetSpec(BaseModel):
    """Une feuille du classeur : un titre optionnel, un tableau, des extras."""

    name: str = Field(..., max_length=31, description="Nom d'onglet (<= 31 car.).")
    title: str | None = Field(
        None, description="Titre affiché en grand au-dessus du tableau (optionnel)."
    )
    columns: list[ColumnSpec] = Field(..., min_length=1)
    rows: list[dict[str, Any]] | list[list[Any]] = Field(
        default_factory=list,
        description="Données : liste d'objets (clé->valeur) OU liste de listes alignées sur 'columns'.",
    )
    freeze_header: bool = Field(True, description="Fige la ligne d'entête au défilement.")
    auto_filter: bool = Field(True, description="Active les filtres sur l'entête.")
    banded_rows: bool = Field(True, description="Lignes alternées (zébrage) pour lisibilité.")
    totals_row: bool = Field(
        False, description="Ajoute une ligne de totaux (cf. ColumnSpec.total)."
    )
    charts: list[ChartSpec] = Field(default_factory=list)
    conditional_formats: list[ConditionalFormatSpec] = Field(default_factory=list)

    @field_validator("name")
    @classmethod
    def _clean_name(cls, v: str) -> str:
        # Excel interdit ces caractères dans un nom d'onglet.
        for ch in r"[]:*?/\\":
            v = v.replace(ch, " ")
        return v.strip() or "Feuille"


class WorkbookSpec(BaseModel):
    """Spécification complète d'un classeur — c'est le contrat du tool MCP."""

    sheets: list[SheetSpec] = Field(..., min_length=1)
    title: str | None = Field(None, description="Titre du document (métadonnées + nom de fichier).")
    author: str | None = Field(None, description="Auteur (métadonnées du fichier).")
    subject: str | None = Field(None, description="Sujet (métadonnées du fichier).")
    theme: Literal["cleyrop", "default", "minimal"] = Field(
        "cleyrop", description="Thème de mise en forme appliqué par le moteur de rendu."
    )
    doc_type: str = Field(
        "export",
        description="Type de document, utilisé dans le nommage du fichier (ex: 'rapport', 'facture').",
    )
