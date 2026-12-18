"""Numerazione condivisa per gli storici della macchina e dei kit."""

from copy import copy
from pathlib import Path
from shutil import copyfile
from tempfile import NamedTemporaryFile
import os

from openpyxl import load_workbook

from utility import EXPECTED_COLUMNS, VERSIONED_XLSX, get_last_file_version, save_workbook_atomic


MACHINE_HISTORY_DIRECTORY = "STORICO_DISTINTE_MACCHINA"
KIT_HISTORY_DIRECTORY = "STORICO_DISTINTE_KIT"
LEGACY_HISTORY_DIRECTORY = "STORICO_DISTINTE"


def history_paths(directory, stem):
    directory = Path(directory)
    legacy = directory.with_name(LEGACY_HISTORY_DIRECTORY)
    if legacy.is_dir() and not directory.exists():
        legacy.rename(directory)

    # Se esistono entrambe le cartelle, cerca la versione più alta senza unire gli archivi.
    previous = None
    latest_version = -1
    for folder in (directory, legacy):
        latest = get_last_file_version(folder, base=stem)
        if latest == "vuoto":
            continue
        version = int(VERSIONED_XLSX.fullmatch(latest)["version"])
        if version > latest_version:
            previous = folder / latest
            latest_version = version
    version = latest_version + 1
    return previous, directory / f"{stem}_{version}.xlsx", version


def open_change_report(path, templates, version):
    title = str(version)
    if not Path(path).is_file():
        workbook = templates.new_report()
        sheet = workbook.active
    else:
        workbook = load_workbook(path)
        # In un vecchio report, il primo foglio può contenere modifiche reali.
        # Copia l'impaginazione e ripristina l'area dati dal modello vuoto.
        sheet = workbook.copy_worksheet(workbook.worksheets[0])
        blank = templates.new_report()
        try:
            model = blank.active
            for row in sheet.iter_rows(min_row=4, max_col=EXPECTED_COLUMNS):
                for cell in row:
                    if cell.value is None:
                        continue
                    template_cell = model[cell.coordinate]
                    cell.value = template_cell.value
                    for attr in ("font", "fill", "border", "alignment", "number_format", "protection"):
                        setattr(cell, attr, copy(getattr(template_cell, attr)))
        finally:
            blank.close()
    if title in workbook.sheetnames and workbook[title] is not sheet:
        # Conserva i fogli già presenti nei report delle versioni precedenti.
        workbook[title].title = f"{title} precedente"
    sheet.title = title
    return workbook, sheet


def save_history_version(source, destination, workbook=None, report_path=None):
    """Pubblica uno snapshot completo, senza sovrascrivere una versione già archiviata."""
    destination.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=destination.parent, suffix=".tmp", delete=False) as handle:
        temporary = Path(handle.name)
    try:
        copyfile(source, temporary)
        if os.name == "nt":
            temporary.rename(destination)
        else:
            os.link(temporary, destination)
        if workbook is not None:
            try:
                save_workbook_atomic(workbook, report_path)
            except Exception:
                destination.unlink()
                raise
    finally:
        temporary.unlink(missing_ok=True)
