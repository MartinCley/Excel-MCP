"""Moteur de rendu : transforme un :class:`WorkbookSpec` en fichier .xlsx via openpyxl.

C'est la brique « Moteur de rendu » du flux
``LLM -> Contenu structuré -> Moteur de rendu -> Fichier final``.
Aucune logique métier ici, uniquement de la mise en page déterministe.
"""

from __future__ import annotations

import datetime as dt
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .models import ChartSpec, ColumnSpec, ColumnType, SheetSpec, WorkbookSpec
from .themes import Theme, get_theme

# Largeur de colonne min/max (en caractères) pour l'auto-ajustement.
_MIN_WIDTH = 10
_MAX_WIDTH = 60


def _coerce(value: Any, col_type: ColumnType) -> Any:
    """Convertit une valeur JSON brute vers le type Python attendu par Excel."""
    if value is None or value == "":
        return None
    if col_type in (ColumnType.date, ColumnType.datetime) and isinstance(value, str):
        try:
            # Accepte 'YYYY-MM-DD', ISO complet, avec ou sans 'Z'.
            parsed = dt.datetime.fromisoformat(value.replace("Z", "+00:00"))
            return parsed.date() if col_type == ColumnType.date else parsed
        except ValueError:
            return value  # laisse la chaîne telle quelle si non parsable
    if col_type in (ColumnType.number, ColumnType.currency, ColumnType.percent) and isinstance(value, str):
        try:
            return float(value.replace(",", ".").replace(" ", ""))
        except ValueError:
            return value
    if col_type == ColumnType.integer and isinstance(value, str):
        try:
            return int(float(value))
        except ValueError:
            return value
    return value


def _row_values(row: dict[str, Any] | list[Any], columns: list[ColumnSpec]) -> list[Any]:
    """Aligne une ligne (dict ou liste) sur l'ordre des colonnes."""
    if isinstance(row, dict):
        return [_coerce(row.get(c.effective_key), c.type) for c in columns]
    # liste : on tronque/complète pour matcher le nombre de colonnes
    out: list[Any] = []
    for i, c in enumerate(columns):
        out.append(_coerce(row[i], c.type) if i < len(row) else None)
    return out


def _resolve_column_index(ref: str, columns: list[ColumnSpec]) -> int | None:
    """Trouve l'index 0-based d'une colonne par son header ou sa key."""
    for i, c in enumerate(columns):
        if ref in (c.header, c.effective_key):
            return i
    return None


def _render_sheet(ws: Worksheet, spec: SheetSpec, theme: Theme) -> None:
    thin = Side(style="thin", color=theme.border_color)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill("solid", fgColor=theme.header_fill)
    band_fill = PatternFill("solid", fgColor=theme.band_fill)
    totals_fill = PatternFill("solid", fgColor=theme.totals_fill)

    header_font = Font(name=theme.font_name, size=theme.header_size, bold=True, color=theme.header_font)
    body_font = Font(name=theme.font_name, size=theme.body_size)
    title_font = Font(name=theme.font_name, size=theme.title_size, bold=True, color=theme.title_font)

    columns = spec.columns
    n_cols = len(columns)
    cursor = 1  # ligne courante (1-based)

    # --- Titre optionnel ---
    if spec.title:
        ws.cell(row=cursor, column=1, value=spec.title).font = title_font
        if n_cols > 1:
            ws.merge_cells(start_row=cursor, start_column=1, end_row=cursor, end_column=n_cols)
        ws.cell(row=cursor, column=1).alignment = Alignment(vertical="center")
        ws.row_dimensions[cursor].height = theme.title_size + 12
        cursor += 2  # une ligne vide de respiration

    header_row = cursor

    # --- Entête ---
    for j, col in enumerate(columns, start=1):
        cell = ws.cell(row=header_row, column=j, value=col.header)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 22

    # --- Données ---
    first_data_row = header_row + 1
    for r, row in enumerate(spec.rows):
        excel_row = first_data_row + r
        values = _row_values(row, columns)
        for j, (col, val) in enumerate(zip(columns, values), start=1):
            cell = ws.cell(row=excel_row, column=j, value=val)
            cell.font = body_font
            cell.border = border
            fmt = col.effective_format
            if fmt:
                cell.number_format = fmt
            if col.type in (ColumnType.number, ColumnType.integer, ColumnType.currency, ColumnType.percent):
                cell.alignment = Alignment(horizontal="right")
            if spec.banded_rows and r % 2 == 1:
                cell.fill = band_fill
    last_data_row = first_data_row + len(spec.rows) - 1 if spec.rows else header_row

    # --- Ligne de totaux ---
    if spec.totals_row and spec.rows:
        totals_row = last_data_row + 1
        for j, col in enumerate(columns, start=1):
            cell = ws.cell(row=totals_row, column=j)
            cell.fill = totals_fill
            cell.border = border
            cell.font = Font(name=theme.font_name, size=theme.body_size, bold=True)
            if j == 1 and not col.total:
                cell.value = "Total"
                continue
            if not col.total:
                continue
            col_letter = get_column_letter(j)
            rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
            funcs = {"sum": "SUM", "avg": "AVERAGE", "count": "COUNT", "min": "MIN", "max": "MAX"}
            cell.value = f"={funcs[col.total]}({rng})"
            if col.effective_format:
                cell.number_format = col.effective_format
            cell.alignment = Alignment(horizontal="right")

    # --- Largeurs de colonnes (explicites ou auto) ---
    _apply_column_widths(ws, spec, columns, header_row, last_data_row)

    # --- Figer l'entête ---
    if spec.freeze_header:
        ws.freeze_panes = ws.cell(row=first_data_row, column=1)

    # --- Filtres ---
    if spec.auto_filter and spec.rows:
        ws.auto_filter.ref = f"{get_column_letter(1)}{header_row}:{get_column_letter(n_cols)}{last_data_row}"

    # --- Mise en forme conditionnelle ---
    _apply_conditional_formats(ws, spec, columns, first_data_row, last_data_row)

    # --- Graphiques ---
    for chart in spec.charts:
        _add_chart(ws, chart, columns, header_row, first_data_row, last_data_row, n_cols)


def _apply_column_widths(
    ws: Worksheet, spec: SheetSpec, columns: list[ColumnSpec], header_row: int, last_data_row: int
) -> None:
    for j, col in enumerate(columns, start=1):
        letter = get_column_letter(j)
        if col.width is not None:
            ws.column_dimensions[letter].width = col.width
            continue
        # Auto : max longueur affichée sur l'entête + les cellules.
        longest = len(str(col.header))
        for r in range(header_row + 1, last_data_row + 1):
            v = ws.cell(row=r, column=j).value
            if v is not None and not (isinstance(v, str) and v.startswith("=")):
                longest = max(longest, len(str(v)))
        ws.column_dimensions[letter].width = max(_MIN_WIDTH, min(_MAX_WIDTH, longest + 3))


def _apply_conditional_formats(
    ws: Worksheet, spec: SheetSpec, columns: list[ColumnSpec], first_data_row: int, last_data_row: int
) -> None:
    if not spec.rows:
        return
    for cf in spec.conditional_formats:
        idx = _resolve_column_index(cf.column, columns)
        if idx is None:
            continue
        letter = get_column_letter(idx + 1)
        rng = f"{letter}{first_data_row}:{letter}{last_data_row}"
        if cf.rule == "color_scale":
            ws.conditional_formatting.add(
                rng,
                ColorScaleRule(
                    start_type="min", start_color="FFF8696B",
                    mid_type="percentile", mid_value=50, mid_color="FFFFEB84",
                    end_type="max", end_color="FF63BE7B",
                ),
            )
        elif cf.rule == "data_bar":
            ws.conditional_formatting.add(
                rng, DataBarRule(start_type="min", end_type="max", color="FF638EC6")
            )
        elif cf.rule in ("greater_than", "less_than") and cf.threshold is not None:
            op = "greaterThan" if cf.rule == "greater_than" else "lessThan"
            fill = PatternFill("solid", fgColor="FFC6EFCE" if op == "greaterThan" else "FFFFC7CE")
            ws.conditional_formatting.add(
                rng, CellIsRule(operator=op, formula=[str(cf.threshold)], fill=fill)
            )


def _add_chart(
    ws: Worksheet,
    chart: ChartSpec,
    columns: list[ColumnSpec],
    header_row: int,
    first_data_row: int,
    last_data_row: int,
    n_cols: int,
) -> None:
    if not (first_data_row <= last_data_row):
        return  # pas de données -> pas de graphique
    cat_idx = _resolve_column_index(chart.category_column, columns)
    val_idx = [i for ref in chart.value_columns if (i := _resolve_column_index(ref, columns)) is not None]
    if cat_idx is None or not val_idx:
        return

    chart_obj = {"bar": BarChart, "line": LineChart, "pie": PieChart}[chart.type]()
    if chart.title:
        chart_obj.title = chart.title

    cats = Reference(ws, min_col=cat_idx + 1, min_row=first_data_row, max_row=last_data_row)
    if chart.type == "pie":
        data = Reference(ws, min_col=val_idx[0] + 1, min_row=header_row, max_row=last_data_row)
        chart_obj.add_data(data, titles_from_data=True)
        chart_obj.set_categories(cats)
    else:
        for vi in val_idx:
            data = Reference(ws, min_col=vi + 1, min_row=header_row, max_row=last_data_row)
            chart_obj.add_data(data, titles_from_data=True)
        chart_obj.set_categories(cats)

    chart_obj.height = 8
    chart_obj.width = 16
    anchor = chart.anchor
    if anchor == "auto":
        anchor = f"{get_column_letter(n_cols + 2)}{header_row}"
    ws.add_chart(chart_obj, anchor)


def render_workbook(spec: WorkbookSpec) -> Workbook:
    """Construit et retourne un :class:`openpyxl.Workbook` à partir de la spec."""
    theme = get_theme(spec.theme)
    wb = Workbook()
    wb.remove(wb.active)  # on repart d'un classeur vide

    for sheet_spec in spec.sheets:
        ws = wb.create_sheet(title=sheet_spec.name[:31])
        _render_sheet(ws, sheet_spec, theme)

    # Métadonnées du document.
    props = wb.properties
    if spec.title:
        props.title = spec.title
    if spec.author:
        props.creator = spec.author
    if spec.subject:
        props.subject = spec.subject
    return wb
