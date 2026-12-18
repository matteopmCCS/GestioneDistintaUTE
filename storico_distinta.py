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


def _copy_prepared_sheet(source, workbook):
    """Importa il foglio 1 nel report creato con un modello precedente."""
    sheet = workbook.create_sheet()
    styles = {}

    def copy_style(origin, target):
        if not origin.has_style:
            return
        key = tuple(origin._style)
        if key not in styles:
            for attr in ("font", "fill", "border", "alignment", "number_format", "protection"):
                setattr(target, attr, copy(getattr(origin, attr)))
            styles[key] = target._style
        target._style = copy(styles[key])

    for (row, column), origin in source._cells.items():
        cell = sheet.cell(row, column, copy(origin.value))
        cell.data_type = origin.data_type
        copy_style(origin, cell)
        if origin.comment:
            cell.comment = copy(origin.comment)
        if origin.hyperlink:
            cell.hyperlink = copy(origin.hyperlink)
    for attr in ("row_dimensions", "column_dimensions"):
        for key, origin in getattr(source, attr).items():
            dimension = copy(origin)
            dimension.parent = sheet
            dimension._style = None
            copy_style(origin, dimension)
            getattr(sheet, attr)[key] = dimension
    sheet.sheet_format = copy(source.sheet_format)
    sheet.sheet_properties = copy(source.sheet_properties)
    sheet.page_setup = copy(source.page_setup)
    sheet.page_setup._parent = sheet
    sheet.page_margins = copy(source.page_margins)
    sheet.print_options = copy(source.print_options)
    sheet.print_title_rows = source.print_title_rows
    sheet.print_title_cols = source.print_title_cols
    if source.print_area:
        sheet.print_area = sorted(str(area) for area in source._print_area.ranges)
    for area in source.merged_cells.ranges:
        sheet.merge_cells(str(area))
    _copy_report_layout(source, sheet)
    return sheet


def _copy_report_layout(source, sheet):
    for attr in ("views", "auto_filter", "HeaderFooter", "data_validations", "conditional_formatting"):
        setattr(sheet, attr, deepcopy(getattr(source, attr)))
    for image in source._images:
        sheet.add_image(deepcopy(image))


def _copy_blank_report_sheet(workbook, templates, source):
    sheet = workbook.copy_worksheet(source)
    _copy_report_layout(source, sheet)
    with_template = templates.new_report()
    try:
        model = with_template["1"] if source.title == "1" and "1" in with_template else with_template.active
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
        baseline = workbook["0"] if "0" in workbook else workbook.active
        for sheet in list(workbook.worksheets):
            if sheet is not baseline and sheet.title != "1":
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
            baseline = _copy_blank_report_sheet(workbook, templates, workbook.worksheets[0])
            baseline.title = "0"
            workbook.move_sheet(baseline, offset=-workbook.index(baseline))
            repaired = True
        else:
            baseline = workbook["0"]
    if version == 0:
        return workbook, baseline, repaired
    if version == 1:
        if "1" in workbook and not _contains_changes(workbook["1"]):
            return workbook, workbook["1"], repaired
        if "1" not in workbook:
            model = templates.new_report()
            try:
                if "1" in model:
                    return workbook, _copy_prepared_sheet(model["1"], workbook), repaired
            finally:
                model.close()
    source = workbook["1"] if version > 1 and "1" in workbook else baseline
    return workbook, _copy_blank_report_sheet(workbook, templates, source), repaired


def finish_change_report(source, destination, workbook, sheet, report_path,
                         templates, version, has_changes, repaired):
    try:
        if not has_changes:
            if sheet.title != str(version):
                workbook.remove(sheet)
            if repaired:
                save_workbook_atomic(workbook, report_path)
            return
        title = str(version)
        if title in workbook.sheetnames and workbook[title] is not sheet:
            existing = workbook[title]
            if _contains_changes(existing):
                raise ValueError(f"{report_path}: il foglio {title} contiene già modifiche.")
            workbook.remove(existing)
        sheet.title = title
        save_history_version(source, destination, templates.apply_source_images(workbook, sheets=[sheet]), report_path)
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
