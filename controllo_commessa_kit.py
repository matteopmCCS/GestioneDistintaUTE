from tempfile import TemporaryDirectory
from pathlib import Path
from utility import read_rows, get_last_file_version
from template_paths import load_templates
from storico_distinta import KIT_HISTORY_DIRECTORY, LEGACY_HISTORY_DIRECTORY, history_paths, save_history_version
from workbook_name import WORKBOOK_NAME
from confronto import aggiorna


def controllo_commessa_kit(templates=None):
    templates = templates or load_templates()

    origin_file = WORKBOOK_NAME
    struct_commessa = read_rows(origin_file)
    current = dict.fromkeys(row[15] for row in struct_commessa if row[15] not in ("", "Kit"))
    # Un kit scomparso non viene rigenerato. La sua copia di lavoro è ancora
    # quella precedente, quindi solo lo storico può indicare cosa rimuovere.
    active_paths = {Path(kit) for kit in current}
    archived = [folder.name for folder in Path(".").iterdir()
                if folder not in active_paths and not folder.is_symlink()
                and any(get_last_file_version(folder / directory,
                                              base=f"{Path(origin_file).stem}_{folder.name}") != "vuoto"
                        for directory in (KIT_HISTORY_DIRECTORY, LEGACY_HISTORY_DIRECTORY))]
    for kit in [*current, *sorted(archived)]:
        stem = f"{Path(origin_file).stem}_{kit}"
        fname_1 = Path(kit) / f"{stem}.xlsx"
        previous, destination, version = history_paths(Path(kit) / KIT_HISTORY_DIRECTORY, stem)
        absent = kit not in current
        if absent and previous is None:
            continue
        print("Controllo modifiche kit " + kit+" in corso...",end="")
        fname_3 = Path(kit) / f"MODIFICHE_DISTINTA_{kit}.xlsx"
        if previous is not None:

            # Le vecchie versioni potevano contenere la distinta completa.
            vecchia_commessa = [row for row in read_rows(previous) if row[15] == kit]
            if absent:
                if not vecchia_commessa:
                    print("già archiviato senza componenti.")
                    continue
                nome_commessa, data_modifica = kit, struct_commessa[1][5]
                nuova_commessa = []
            else:
                nuova_commessa = read_rows(fname_1)
                nome_commessa = nuova_commessa[0][5]
                data_modifica = nuova_commessa[1][5]
                nuova_commessa = [row for row in nuova_commessa if row[15] == kit]

            if absent:
                # Archivia una distinta vuota per non ripetere la rimozione e
                # riconoscere un eventuale reinserimento, senza toccare gli export.
                with TemporaryDirectory() as temp:
                    empty_path = Path(temp) / "kit.xlsx"
                    empty = templates.new_model()
                    try:
                        empty.active["F1"] = kit
                        empty.active["F2"] = data_modifica
                        empty.save(empty_path)
                    finally:
                        empty.close()
                    aggiorna(vecchia_commessa, nuova_commessa, nome_commessa, data_modifica,
                             empty_path, destination, fname_3, templates, version)
            else:
                aggiorna(vecchia_commessa, nuova_commessa, nome_commessa, data_modifica,
                         fname_1, destination, fname_3, templates, version)
            print("completato!")
        else:
            save_history_version(fname_1, destination)
            print("Prima versione archiviata.")
