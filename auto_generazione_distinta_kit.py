from pathlib import Path
from utility import read_rows, save_workbook_atomic
from template_paths import load_templates
from esportazione import esporta
from shutil import copyfile


def auto_generazione_distinta_kit(templates=None):
    templates = templates or load_templates()
    print("\nGenerazione distinta kit in corso...")

    RIGA_INIZIALE_COPY = 4

    fname = 'CCS_Distinta articoli Posizioni.xlsx'

    excel_structure_commessa = read_rows(fname)
    data_creazione = excel_structure_commessa[1][5]

    rows_by_kit = {}
    for row in excel_structure_commessa:
        kit = row[15]
        if kit not in ("", "Kit"):
            rows_by_kit.setdefault(kit, []).append(row)

    # creo cartelle per ogni kit presente
    for k in rows_by_kit:
        for directory in ("COMPOSIZIONE_DISTINTE", "NAVISION"):
            (Path(k) / directory).mkdir(parents=True, exist_ok=True)

    for kit, kit_rows in rows_by_kit.items():
        print("")
        print("Analisi kit: " + kit)
        #creo una copia della distinta filtrata per kit in ogni folder COMPOSIZIONE_DISTINTA di ogni kit
        copy_name_file = kit+'/CCS_Distinta articoli Posizioni_'+ kit + '.xlsx'

        wbc = templates.new_model()
        wsc = wbc.active
        wsc.cell(row=1, column=6).value = kit
        wsc.cell(row=2, column=6).value = data_creazione
        for row_index, row in enumerate(kit_rows, start=1):
            if row_index == 1 or row_index % 1000 == 0:
                print(f"  Copia kit {kit}: righe {row_index}/{len(kit_rows)}", flush=True)
            for column, value in enumerate(row, start=1):
                wsc.cell(row=RIGA_INIZIALE_COPY + row_index - 1, column=column, value=value)
        save_workbook_atomic(wbc, copy_name_file)
        wbc.close()
        del wsc, wbc

        #creo una copia della distinta KIT in COMPOSIZIONE DISTINTE
        copy_name_file_compdist= kit + '/COMPOSIZIONE_DISTINTE/' + kit + '_Distinta_Articoli_Posizioni.xlsx'
        copyfile(copy_name_file, copy_name_file_compdist)
        esporta(kit_rows, templates, kit, data_creazione, kit=True)
