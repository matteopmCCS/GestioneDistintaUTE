"""Verifica della distinta UTE senza enumerare la cartella di rete."""

from pathlib import Path

WORKBOOK_NAME = "CCS_Distinta articoli Posizioni.xlsx"


def resolve_workbook(selection):
    if not selection:
        raise ValueError("Seleziona la distinta o la cartella di lavoro.")
    path = Path(selection).expanduser().absolute()
    if path.is_dir():
        path /= WORKBOOK_NAME
    if not path.is_file():
        raise FileNotFoundError(f"Distinta non trovata: {path}")
    if path.name.casefold() != WORKBOOK_NAME.casefold():
        raise ValueError(f'Il nome richiesto è "{WORKBOOK_NAME}".')
    return path
