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


def _copy_template_sheet(model, sheet):
    # Gli stili numerici sono indici locali al file Excel. Registra gli stili
    # del modello nel report di destinazione prima di riutilizzarli.
    styles = {}

    def copy_style(source, target):
        if not source.has_style:
            return
        key = tuple(source._style)
        if key not in styles:
            for attr in ("font", "fill", "border", "alignment", "number_format", "protection"):
                setattr(target, attr, copy(getattr(source, attr)))
            styles[key] = copy(target._style)
        target._style = copy(styles[key])

    for (row, column), source in model._cells.items():
        cell = sheet.cell(row, column)
        cell.value = copy(source.value)
        cell.data_type = source.data_type
        copy_style(source, cell)
        if source.comment:
            cell.comment = copy(source.comment)
        if source.hyperlink:
            cell.hyperlink = copy(source.hyperlink)
    for attr in ("row_dimensions", "column_dimensions"):
        for key, source in getattr(model, attr).items():
            dimension = copy(source)
            dimension.parent = sheet
            dimension._style = None
            copy_style(source, dimension)
            getattr(sheet, attr)[key] = dimension
    for attr in ("sheet_format", "sheet_properties", "page_margins", "page_setup",
                 "print_options", "views", "auto_filter", "HeaderFooter",
                 "data_validations", "conditional_formatting", "row_breaks", "col_breaks"):
        setattr(sheet, attr, deepcopy(getattr(model, attr)))
    sheet.page_setup._parent = sheet
    sheet.print_title_rows = model.print_title_rows
    sheet.print_title_cols = model.print_title_cols
    if model.print_area:
        sheet.print_area = sorted(str(rng) for rng in model._print_area.ranges)
    for area in model.merged_cells.ranges:
        sheet.merge_cells(str(area))
    for image in model._images:
        sheet.add_image(deepcopy(image))


def open_change_report(path, templates, version):
    title = str(version)
    blank = templates.new_report()
    try:
        # Il modello aziendale può contenere anche il layout UTM con Kit in R.
        candidates = [ws for ws in blank.worksheets
                      if str(ws.cell(row=3, column=EXPECTED_COLUMNS).value).strip().casefold() == "kit"]
        if not candidates:
            raise ValueError("Il modello del report UTE deve avere l'intestazione Kit nella cella P3.")
        model = blank.active if blank.active in candidates else candidates[0]
        if Path(path).is_file():
            workbook = load_workbook(path)
            sheet = workbook.create_sheet()
            _copy_template_sheet(model, sheet)
        else:
            workbook = blank
            sheet = model
            for other in list(workbook.worksheets):
                if other is not sheet:
                    workbook.remove(other)
            sheet.sheet_state = "visible"
            workbook.active = sheet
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
