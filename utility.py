"""Funzioni condivise per la lettura e la gestione delle distinte."""

from pathlib import Path
import re
import os
import tempfile
from functools import lru_cache

from openpyxl import load_workbook

from template_paths import load_templates
from workbook_name import WORKBOOK_NAME


EXPECTED_COLUMNS = 16
VERSIONED_XLSX = re.compile(r"^(?P<base>.+)_(?P<version>\d+)\.xlsx$", re.IGNORECASE)
_DIGITS = re.compile(r"\D+")


def read_source_workbook(fname):
    path = Path(fname).resolve()
    stat = path.stat()
    return _source_rows(str(path), stat.st_mtime_ns, stat.st_size)


@lru_cache(maxsize=1)
def _source_rows(path, modified_ns, file_size):
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook.worksheets[0]
        width = max(sheet.max_column or 0, EXPECTED_COLUMNS)
        return tuple(sheet.iter_rows(max_col=width, values_only=True))
    finally:
        workbook.close()


def clear_workbook_caches():
    _source_rows.cache_clear()
    _read_main_structure_cached.cache_clear()


def _normalized_rows(values):
    for row in values:
        fields = tuple("" if value is None else str(value) for value in row[:EXPECTED_COLUMNS])
        if any(fields):
            yield fields


def get_structure_from_xlsx(fname):
    """Restituisce le prime 16 colonne come stringhe, ignorando righe vuote.

    Mantiene il formato storico (lista di liste) usato dai moduli esistenti.
    Il workbook viene letto in modalità streaming e sempre chiuso.
    """
    return [list(row) for row in read_rows(fname)]


def read_rows(fname):
    """Vista immutabile per evitare copie nelle fasi di sola lettura."""
    path = Path(fname).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"File distinta non trovato: {path}")

    stat = path.stat()
    if path.name.casefold() == WORKBOOK_NAME.casefold():
        return _read_main_structure_cached(str(path), stat.st_mtime_ns, stat.st_size)
    return _read_structure(str(path))


@lru_cache(maxsize=1)
def _read_main_structure_cached(path, modified_ns, file_size):
    return tuple(_normalized_rows(_source_rows(path, modified_ns, file_size)))


def _read_structure(path):
    workbook = load_workbook(filename=path, data_only=True, read_only=True)
    try:
        sheet = workbook.worksheets[0]
        return tuple(_normalized_rows(sheet.iter_rows(max_col=EXPECTED_COLUMNS, values_only=True)))
    finally:
        workbook.close()


def text_rows(sheet):
    # I valori testuali scritti dal generatore sono già disponibili in memoria.
    # Per date, formule e numeri mantieni la lettura dei valori salvati da Excel.
    if sheet is not None:
        rows = []
        for values in sheet.iter_rows(max_col=EXPECTED_COLUMNS, values_only=True):
            if any(value is not None and (not isinstance(value, str) or value.startswith("="))
                   for value in values):
                break
            if any(values):
                rows.append(tuple(value or "" for value in values))
        else:
            return rows
    return None


def is_duplicate(row, seen):
    """La prima occorrenza di una posizione è valida nel suo ambito."""
    key = (*row[:5], row[15])
    if key in seen:
        return True
    seen.add(key)
    return False


def write_error_row(sheet, number, row, duplicate):
    for column, value in enumerate(row, start=1):
        sheet.cell(number, column).value = value
    if duplicate:
        from openpyxl.comments import Comment
        sheet.cell(number, 5).comment = Comment(
            "Riga duplicata: stessa pagina, Nome (SEF), funzione, luogo e codice articolo "
            "nella stessa distinta.", "GeneratoreDistinta_UTE"
        )


def index_rows_by_identity(rows, include_kit=False):
    """Indicizza righe per i campi d'identità usati dai confronti storico.

    Mantiene l'ordine originale dei duplicati, così i chiamanti possono
    esaminare gli stessi candidati nello stesso ordine del doppio ciclo.
    """
    indexed = {}
    for row in rows:
        has_kit = row[15] != ""
        if has_kit != include_kit:
            continue
        key = tuple(row[:5]) + ((row[15],) if include_kit else ())
        indexed.setdefault(key, []).append(row)
    return indexed


def is_valid_article_number(value, limit=5000):
    """Replica il limite storico ma tratta in modo sicuro codici non numerici."""
    digits = _DIGITS.sub("", str(value or ""))
    return bool(digits) and int(digits) < limit


def is_valid_quantity(value):
    """Accetta quantità intere almeno pari a uno, senza interrompere il flusso."""
    try:
        return int(str(value).strip()) >= 1
    except (TypeError, ValueError):
        return False


def save_workbook_atomic(workbook, destination):
    """Salva prima un XLSX temporaneo e pubblica il file solo se completo."""
    path = Path(destination)
    path.parent.mkdir(parents=True, exist_ok=True)
    handle = tempfile.NamedTemporaryFile(
        prefix=f"{path.stem}.", suffix=path.suffix, dir=path.parent, delete=False
    )
    temporary = Path(handle.name)
    handle.close()
    try:
        workbook.save(temporary)
        os.replace(temporary, path)
    finally:
        if temporary.exists():
            temporary.unlink()


def get_last_file_version_old(path):
    """Compatibilità con la vecchia funzione; ora restituisce il nome singolo."""
    latest = get_last_file_version(path)
    return [] if latest == "vuoto" else [latest]


def get_last_file_version(path, *, base=None):
    """Trova il file Excel con suffisso numerico di versione più alto.

    Considera solo file che terminano con ``_<numero>.xlsx``. Restituisce il
    nome del file (non il percorso), per compatibilità con i chiamanti storici,
    oppure ``"vuoto"`` quando non esiste una versione valida.
    """
    folder = Path(path)
    if not folder.is_dir():
        return "vuoto"

    latest = None
    for item in folder.iterdir():
        match = VERSIONED_XLSX.fullmatch(item.name)
        if not match or (base is not None and match["base"].casefold() != base.casefold()):
            continue
        candidate = (int(match["version"]), item.name.casefold(), item.name)
        if (latest is None or candidate > latest) and item.is_file():
            latest = candidate
    return latest[2] if latest else "vuoto"


def removeKit(filename, templates=None):
    """Crea nella cartella di output la distinta contenente solo righe non kit."""
    rows = read_rows(filename)
    if len(rows) < 2:
        raise ValueError(f"La distinta {filename} non contiene intestazione e data attese")

    name_commessa_entire = rows[0][5]
    name_commessa = name_commessa_entire.split("_")[0]
    output_dir = Path("COMPOSIZIONE_DISTINTE")
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{name_commessa}_Distinta_Articoli_Posizioni.xlsx"
    workbook = (templates or load_templates()).new_model()
    try:
        sheet = workbook.active
        sheet.cell(row=1, column=6, value=name_commessa)
        sheet.cell(row=2, column=6, value=rows[1][5])

        target_row = 4
        for index, row in enumerate(rows):
            if index > 2 and row[15] == "":
                for column, value in enumerate(row, start=1):
                    sheet.cell(row=target_row, column=column, value=value)
                target_row += 1

        save_workbook_atomic(workbook, output_path)
        return text_rows(workbook.worksheets[0])
    finally:
        workbook.close()

