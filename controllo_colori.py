from collections import defaultdict, deque
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from transazione import report_aggiornato
from utility import save_workbook_atomic


RED = ("00FF0000", "FFFF0000")
GREEN = ("008FBC8F", "FF8FBC8F")
ORANGE = PatternFill(start_color="00FFFF99", end_color="00FFA500", fill_type="solid")


def _highlight_modified_codes(sheet):
    green_cells = defaultdict(deque)
    red_cells = defaultdict(deque)
    green_codes = set()
    red_codes = []

    for row in sheet.iter_rows():
        empty_cells = 0
        row_color = None
        for cell in row:
            value = cell.value
            empty_cells += value is None
            color = cell.fill.fgColor.rgb
            if color in RED:
                red_cells[value].append(cell)
                row_color = RED
            elif color in GREEN:
                green_cells[value].append(cell)
                row_color = GREEN

        if empty_cells < 12:
            if row_color is RED:
                red_codes.append(row[4].value)
            elif row_color is GREEN:
                green_codes.add(row[4].value)

    for code in red_codes:
        if code not in green_codes or not green_cells[code]:
            continue

        green_cell = green_cells[code].popleft()
        green_cell.fill = ORANGE

        # Il controllo storico cerca la cella rossa dalle righe successive.
        # Per i duplicati, le celle verdi vengono elaborate in ordine di riga.
        candidates = red_cells[code]
        while candidates and candidates[0].row <= green_cell.row:
            candidates.popleft()
        if candidates:
            candidates.popleft().fill = ORANGE


def highlight_workbook(path):
    if not report_aggiornato(path) or not Path(path).is_file():
        return

    workbook = load_workbook(path)
    try:
        _highlight_modified_codes(workbook.worksheets[-1])
        save_workbook_atomic(workbook, path)
    finally:
        workbook.close()


def controllo_colori():
    print("\nControllo colori distinta in corso...", end="")
    highlight_workbook("MODIFICHE_DISTINTA.xlsx")
    print("completato!")
