"""Suddivisione per luogo e scrittura delle distinte standard e kit."""

import csv
import re
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook

from create_pdf import create_pdf
from utility import TEMPLATE_PATH, is_valid_article_number, is_valid_quantity, save_workbook_atomic


LOCATION_CODE = re.compile(r"(?:[MC][A-Z0-9_-]*|BM)")
ARTICLE_DIGITS = re.compile(r"[^0-9]")


def salva_distinta(path, name, date, rows):
    workbook = load_workbook(TEMPLATE_PATH)
    try:
        sheet = workbook.active
        sheet.cell(row=1, column=6, value=name)
        sheet.cell(row=2, column=6, value=date)
        for row_number, row in enumerate(rows, start=4):
            for column, value in enumerate(row, start=1):
                sheet.cell(row=row_number, column=column, value=value)
        save_workbook_atomic(workbook, path)
    finally:
        workbook.close()


def _salva_csv(path, rows, kit):
    unit, quantity = ("Um", "Qtà") if kit else ("um", "qtà")
    file = NamedTemporaryFile(mode="w", newline="", dir=path.parent, delete=False)
    temporary = Path(file.name)
    try:
        with file:
            writer = csv.writer(file, delimiter=";")
            writer.writerow(["Pag", "Codice Articolo", "", "", "Descrizione",
                             unit, quantity, "", "N Ordine"])
            writer.writerows(
                [row[0], row[4], "", "", row[5], "", row[13], "", row[7]]
                for row in rows
            )
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def _archivia_esportazioni_precedenti(directory, prefix, extensions, current_paths):
    for path in directory.iterdir():
        if (path in current_paths or not path.is_file()
                or not path.name.startswith(prefix) or path.suffix.lower() not in extensions):
            continue

        archive = directory / "OLD"
        archive.mkdir(exist_ok=True)
        destination = archive / path.name
        version = 1
        while destination.exists():
            destination = archive / f"{path.stem}_{version}{path.suffix}"
            version += 1
        path.rename(destination)


def genera_distinte_per_luogo(rows, name, date, composition_dir, navision_dir, *, kit=False):
    by_location = {}
    errors = []

    for row in rows:
        number, reference, function, location, article, description = row[:6]
        location = location.strip()
        parent = location.partition(".")[0].upper()
        valid = (
            LOCATION_CODE.fullmatch(parent)
            and article and description and function
            and not any(" " in value for value in (number, function, location, row[9], row[10]))
            and is_valid_article_number(number) and is_valid_quantity(row[9])
            and (function == "PLC" or ARTICLE_DIGITS.sub("", number) in reference)
        )

        if valid:
            by_location.setdefault(parent, []).append(row)

        # Le segnalazioni di obsolescenza e di riferimento restano anche
        # quando la riga soddisfa i criteri di esportazione.
        if not valid or row[14] == "X" or (function != "PLC" and number not in reference):
            errors.append(row)

    composition_prefix = f"{name}_Distinta_Articoli_Posizioni_"
    csv_prefix = f"{name}_"
    composition_paths = set()
    csv_paths = set()
    for location, location_rows in by_location.items():
        print(f"Analisi {location} ({name}): {len(location_rows)} righe", flush=True)
        xlsx_path = composition_dir / f"{composition_prefix}{location}.xlsx"
        csv_path = navision_dir / f"{csv_prefix}{location}.csv"
        salva_distinta(xlsx_path, name, date, location_rows)
        create_pdf(str(xlsx_path))
        _salva_csv(csv_path, location_rows, kit)
        composition_paths.update((xlsx_path, xlsx_path.with_suffix(".pdf")))
        csv_paths.add(csv_path)

    if errors:
        error_path = composition_dir / f"{composition_prefix}errori.xlsx"
        salva_distinta(error_path, name, date, errors)
        composition_paths.add(error_path)

    _archivia_esportazioni_precedenti(composition_dir, composition_prefix, (".xlsx", ".pdf"), composition_paths)
    _archivia_esportazioni_precedenti(navision_dir, csv_prefix, (".csv",), csv_paths)
