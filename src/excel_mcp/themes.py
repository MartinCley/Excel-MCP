"""Thèmes de mise en forme appliqués par le moteur de rendu.

Un thème = un jeu de couleurs/polices. Le contenu (models) en est totalement
ignorant, ce qui permet de changer le rendu sans toucher au prompt LLM.
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Theme:
    name: str
    font_name: str
    title_size: int
    header_size: int
    body_size: int
    # Couleurs au format ARGB hex (sans '#').
    header_fill: str
    header_font: str
    title_font: str
    band_fill: str
    border_color: str
    totals_fill: str


THEMES: dict[str, Theme] = {
    # Palette corporate Cleyrop (bleu nuit + accent).
    "cleyrop": Theme(
        name="cleyrop",
        font_name="Calibri",
        title_size=18,
        header_size=11,
        body_size=11,
        header_fill="FF1F2A44",   # bleu nuit
        header_font="FFFFFFFF",   # blanc
        title_font="FF1F2A44",
        band_fill="FFF2F4F8",     # gris très clair
        border_color="FFD0D5DD",
        totals_fill="FFE7EBF2",
    ),
    "default": Theme(
        name="default",
        font_name="Calibri",
        title_size=16,
        header_size=11,
        body_size=11,
        header_fill="FF4472C4",
        header_font="FFFFFFFF",
        title_font="FF44546A",
        band_fill="FFEDF2FB",
        border_color="FFBFBFBF",
        totals_fill="FFD9E1F2",
    ),
    "minimal": Theme(
        name="minimal",
        font_name="Calibri",
        title_size=14,
        header_size=11,
        body_size=11,
        header_fill="FFFFFFFF",
        header_font="FF000000",
        title_font="FF000000",
        band_fill="FFFFFFFF",
        border_color="FFE0E0E0",
        totals_fill="FFF5F5F5",
    ),
}


def get_theme(name: str) -> Theme:
    return THEMES.get(name, THEMES["default"])
