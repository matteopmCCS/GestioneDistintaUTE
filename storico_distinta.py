"""Numerazione condivisa per gli storici della macchina e dei kit."""

from copy import copy, deepcopy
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


def _copy_blank_report_sheet(workbook, templates):
    source = workbook.worksheets[0]
    sheet = workbook.copy_worksheet(source)
    for image in source._images:
        sheet.add_image(deepcopy(image))
    with_template = templates.new_report()
    try:
        model = with_template.active
        for row in sheet.iter_rows(min_row=4, max_col=EXPECTED_COLUMNS):
            for cell in row:
                if cell.value is None:
                    continue
                template_cell = model[cell.coordinate]
                cell.value = template_cell.value
                for attr in ("font", "fill", "border", "alignment", "number_format", "protection"):
                    setattr(cell, attr, copy(getattr(template_cell, attr)))
    finally:
        with_template.close()
    return sheet


def _contains_changes(sheet):
    return any(cell.row >= 4 and cell.value not in (None, "") for cell in sheet._cells.values())


def open_change_report(path, templates, version):
    repaired = False
    if not Path(path).is_file():
        workbook = templates.new_report()
        baseline = workbook.active
        for sheet in list(workbook.worksheets):
            if sheet is not baseline:
                workbook.remove(sheet)
        baseline.title = "0"
        workbook.active = baseline
        repaired = True
    else:
        workbook = load_workbook(path)
        # I vecchi report potevano includere un foglio vuoto rinominato
        # durante una collisione con il numero della nuova versione.
        for sheet in list(workbook.worksheets):
            number, separator, suffix = sheet.title.partition(" precedente")
            if (separator and number.isdecimal() and (not suffix or suffix.isdecimal())
                    and number in workbook.sheetnames and not _contains_changes(sheet)):
                workbook.remove(sheet)
                repaired = True
        if "0" not in workbook.sheetnames:
            baseline = _copy_blank_report_sheet(workbook, templates)
            baseline.title = "0"
            workbook.move_sheet(baseline, offset=-workbook.index(baseline))
            repaired = True
        else:
            baseline = workbook["0"]
    if version == 0:
        return workbook, baseline, repaired
    return workbook, _copy_blank_report_sheet(workbook, templates), repaired


def finish_change_report(source, destination, workbook, sheet, report_path,
                         templates, version, has_changes, repaired):
    try:
        if not has_changes:
            workbook.remove(sheet)
            if repaired:
                save_workbook_atomic(templates.apply_source_images(workbook), report_path)
            return
        title = str(version)
        if title in workbook.sheetnames:
            existing = workbook[title]
            if _contains_changes(existing):
                raise ValueError(f"{report_path}: il foglio {title} contiene già modifiche.")
            workbook.remove(existing)
        sheet.title = title
        save_history_version(source, destination, templates.apply_source_images(workbook), report_path)
    finally:
        workbook.close()


def save_initial_history(source, destination, report_path, templates):
    workbook, _, _ = open_change_report(report_path, templates, 0)
    try:
        save_history_version(source, destination, templates.apply_source_images(workbook), report_path)
    finally:
        workbook.close()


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
