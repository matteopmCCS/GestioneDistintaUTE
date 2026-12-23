"""Avvio da interfaccia grafica o da console."""

from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime
import logging
import os
from pathlib import Path
import sys
from functools import partial
from time import perf_counter
import traceback

from transazione import archiviazione
from log_distinta import processing_log_path
from template_paths import TEMPLATE_DIRECTORY, load_templates
from workbook_name import resolve_workbook


class _LogStream:
    def __init__(self, stream, log):
        self.stream = stream
        self.log = log

    def write(self, text):
        written = self.log.write(text)
        if self.stream is not None:
            self.stream.write(text)
        return written

    def flush(self):
        self.log.flush()
        if self.stream is not None:
            self.stream.flush()


def run_pipeline(selection=None, on_stage=None, *, template_directory=TEMPLATE_DIRECTORY):
    """Elabora il file selezionato e scrive i risultati nella sua cartella."""
    if callable(selection) and on_stage is None:
        on_stage, selection = selection, None
    workbook_path = resolve_workbook(selection if selection is not None else os.getcwd())
    template_directory = Path(os.path.abspath(os.path.expanduser(template_directory)))
    log_path = processing_log_path(workbook_path.parent)
    started_at = perf_counter()
    with log_path.open("a", encoding="utf-8", buffering=1) as log:
        log.write(f"\n--- Elaborazione ---\nAvvio: {datetime.now().astimezone().isoformat(timespec='seconds')}\n")
        log.write(f"Distinta: {workbook_path.name}\n")
        log.write(f"Cartella modelli Excel: {template_directory}\n")
        stdout = _LogStream(sys.stdout, log)
        stderr = _LogStream(sys.stderr, log)
        with redirect_stdout(stdout), redirect_stderr(stderr):
            try:
                templates = load_templates(template_directory)
                _process_workbook(workbook_path, on_stage, templates)
            except Exception:
                log.write("\nERRORE: elaborazione interrotta.\n")
                traceback.print_exc(file=log)
                raise
            else:
                log.write("\nElaborazione completata.\n")
            finally:
                log.write(f"Durata: {perf_counter() - started_at:.1f} s\n")


def _process_workbook(workbook_path, on_stage, templates):
    import auto_generazione_distinta as agd
    import auto_generazione_distinta_kit as agdk
    import controllo_commessa as cc
    import controllo_commessa_kit as cck
    import controllo_colori as ccol
    import controllo_colori_kit as ccolk
    from full_history import update_history
    from utility import clear_workbook_caches

    standard_rows = None

    def preview_and_read_images():
        agd.preview()
        templates.read_source_images(workbook_path)

    def generate_standard():
        nonlocal standard_rows
        standard_rows = agd.auto_generazione_distinta(templates)

    def compare_standard():
        nonlocal standard_rows
        cc.controllo_commessa(templates, standard_rows)
        standard_rows = None

    stages = (
        ("Aggiornamento formule Excel", preview_and_read_images),
        ("Generazione distinte standard", generate_standard),
        ("Confronto storico standard", compare_standard),
        ("Controllo colori standard", ccol.controllo_colori),
        ("Generazione distinte kit", partial(agdk.auto_generazione_distinta_kit, templates)),
        ("Confronto storico kit", partial(cck.controllo_commessa_kit, templates)),
        ("Controllo colori kit", ccolk.controllo_colori_kit),
        ("Archiviazione distinta completa", partial(update_history, workbook_path)),
    )
    total = len(stages)
    previous_directory = os.getcwd()
    os.chdir(workbook_path.parent)
    try:
        with archiviazione():
            for index, (description, operation) in enumerate(stages, start=1):
                if on_stage:
                    on_stage(index, total, description)
                print(f"\nFase {index}/{total}: {description}")
                operation()
    finally:
        os.chdir(previous_directory)
        clear_workbook_caches()


def main(argv=None):
    args = list(sys.argv[1:] if argv is None else argv)
    if "--console" in args:
        try:
            args.remove("--console")
            if len(args) > 1:
                raise ValueError("Indica al massimo un file Excel o una cartella di lavoro.")
            run_pipeline(args[0] if args else None)
            return 0
        except Exception:
            logging.exception("Elaborazione non completata")
            return 1

    from interface import launch

    launch(run_pipeline)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
