from pathlib import Path

from confronto import aggiorna
from storico_distinta import MACHINE_HISTORY_DIRECTORY, history_paths, save_history_version
from template_paths import load_templates
from utility import read_rows
from workbook_name import WORKBOOK_NAME


def controllo_commessa(templates=None, standard_rows=None):
    templates = templates or load_templates()
    commessa = read_rows(WORKBOOK_NAME)
    nome = commessa[0][5].split("_")[0]
    source = Path("COMPOSIZIONE_DISTINTE") / f"{nome}_Distinta_Articoli_Posizioni.xlsx"
    previous, destination, version = history_paths(MACHINE_HISTORY_DIRECTORY, Path(WORKBOOK_NAME).stem)
    if previous is None:
        save_history_version(source, destination)
        return
    current = standard_rows if standard_rows is not None else read_rows(source)
    prima = [row for row in read_rows(previous)[3:] if not row[15]]
    dopo = [row for row in current[3:] if not row[15]]
    aggiorna(prima, dopo, nome, commessa[1][5], source, destination,
             "MODIFICHE_DISTINTA.xlsx", templates, version)
