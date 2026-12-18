from utility import *
from template_paths import load_templates
from storico_distinta import KIT_HISTORY_DIRECTORY, history_paths, open_change_report, finish_change_report, save_initial_history
from workbook_name import WORKBOOK_NAME
from openpyxl.styles import Font, PatternFill


def controllo_commessa_kit(templates=None):
    templates = templates or load_templates()

    origin_file = WORKBOOK_NAME
    struct_commessa = read_rows(origin_file)
    kits = []
    kits_column = [row[15] for row in struct_commessa]
    for x in kits_column:
        if x != '':
            if (x != 'Kit'):
                kits.append(x)

    kits_diff = list(dict.fromkeys(kits))
    print("")
    for kit in kits_diff:

        print("Controllo modifiche kit " + kit+" in corso...",end="")
        stem = f"{Path(origin_file).stem}_{kit}"
        fname_1 = Path(kit) / f"{stem}.xlsx"
        previous, destination, version = history_paths(Path(kit) / KIT_HISTORY_DIRECTORY, stem)
        RIGA_INIZIALE = 4
        fname_3 = Path(kit) / f"MODIFICHE_DISTINTA_{kit}.xlsx"
        if previous is not None:

            nuova_commessa = read_rows(fname_1)
            # Le vecchie versioni potevano contenere la distinta completa.
            vecchia_commessa = [row for row in read_rows(previous) if row[15] == kit]
            nome_commessa = nuova_commessa[0][5]
            data_modifica = nuova_commessa[1][5]
            nuova_commessa = [row for row in nuova_commessa if row[15] == kit]

            red_font = Font(color='00FF0000', italic=True)
            red_background = PatternFill(start_color='00FF0000', end_color='00FF0000', fill_type="solid")
            green_font = Font(color='008FBC8F', italic=True)
            green_background = PatternFill(start_color='008FBC8F', end_color='008FBC8F', fill_type="solid")
            black_font = Font(color='00000000')
            yellow_background = PatternFill(start_color='00FFFF99', end_color='00FFFF99', fill_type="solid")
            black_font = Font(color='00000000')
            orange_background = PatternFill(start_color='00FF9900', end_color='00FF9900', fill_type="solid")

            wb, wb_sheet, repaired = open_change_report(fname_3, templates, version)

            # Indicizza le righe per evitare il confronto completo tra le due distinte.
            old_rows_by_key = index_rows_by_identity(vecchia_commessa, include_kit=True)
            new_rows_by_key = index_rows_by_identity(nuova_commessa, include_kit=True)

            # controlla se la riga è uguale
            for row_nc in nuova_commessa:
                flag_trovato = 0
                if row_nc[15] != '':
                    for row_vc in old_rows_by_key.get(tuple(row_nc[:5]) + (row_nc[15],), ()):
                        if row_vc[15] != '':
                                # modifica sulla quantità/lunghezza or kit
                                if ((row_nc[0] == row_vc[0]) and (row_nc[1] == row_vc[1]) and (row_nc[2] == row_vc[2])
                                        and (row_nc[3] == row_vc[3]) and (row_nc[4] == row_vc[4]) and (
                                                row_nc[15] == row_vc[15])
                                        and ((row_nc[9] != row_vc[9]) or (row_nc[10] != row_vc[10]) or (
                                                row_nc[12] != row_vc[12]))):

                                    # copia la riga nel file delle modifiche
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=1).value = row_nc[0]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=2).value = row_nc[1]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=3).value = row_nc[2]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=4).value = row_nc[3]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=5).value = row_nc[4]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=6).value = row_nc[5]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=7).value = row_nc[6]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=8).value = row_nc[7]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=9).value = row_nc[8]

                                    if row_nc[9] != "" and row_vc[9] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_nc[9] + " (" + row_vc[
                                            9] + ")"

                                    if row_nc[9] != "" and row_vc[9] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_nc[9]

                                    if row_nc[9] == "" and row_vc[9] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = " (" + row_vc[9] + ")"

                                    if row_nc[9] == "" and row_vc[9] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = ""

                                    ##

                                    if row_nc[10] != "" and row_vc[10] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_nc[10] + " (" + row_vc[
                                            10] + ")"

                                    if row_nc[10] != "" and row_vc[10] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_nc[10]

                                    if row_nc[10] == "" and row_vc[10] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = " (" + row_vc[10] + ")"

                                    if row_nc[10] == "" and row_vc[10] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = ""

                                    wb_sheet.cell(row=RIGA_INIZIALE, column=12).value = row_nc[11]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=13).value = row_nc[12]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=14).value = row_nc[13]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=15).value = row_nc[14]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=16).value = row_nc[15]

                                    # controlla quantità e lunghezza, se diverso scrivi e colora
                                    if float(row_nc[9]) > float(row_vc[9]):
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = green_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                                        # wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        # print("cambia colore cella in verde")
                                        # cambia colore alla cella in verde perchè è stata aggiunta una qnt

                                    elif float(row_nc[9]) < float(row_vc[9]):
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = red_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                                        # wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        # print("cambia colore cella in rosso")

                                    if row_nc[12] != row_vc[12]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).fill = orange_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).font = black_font

                                    if row_nc[10] == '' or row_vc[10] == '':
                                        # if float(row_nc[10].replace(",", ".")) > float(row_vc[10].replace(",", ".")):
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                        # wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        # print("cambia colore cella in verde")
                                        # cambia colore alla cella in verde perchè è stata aggiunta una qnt

                                        # elif float(row_nc[10].replace(",", ".")) < float(row_vc[10].replace(",", ".")):
                                        #     wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = red_background
                                        #     wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                        #     #wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        #     #print("cambia colore cella in rosso")
                                    else:
                                        if float(row_nc[10].replace(",", ".")) > float(row_vc[10].replace(",", ".")):
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = green_background
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                            # wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                            # print("cambia colore cella in verde")
                                            # cambia colore alla cella in verde perchè è stata aggiunta una qnt

                                        elif float(row_nc[10].replace(",", ".")) < float(row_vc[10].replace(",", ".")):
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = red_background
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                            # wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                            # print("cambia colore cella in rosso")

                                    if row_nc[1] != row_vc[1]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).font = black_font

                                    if row_nc[2] != row_vc[2]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).font = black_font

                                    if row_nc[3] != row_vc[3]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).font = black_font

                                    if row_nc[4] != row_vc[4]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).font = black_font

                                    RIGA_INIZIALE = RIGA_INIZIALE + 1
                                    flag_trovato = 1
                                    break
                                elif ((row_nc[0] == row_vc[0]) and (row_nc[1] == row_vc[1]) and (
                                        row_nc[2] == row_vc[2]) and (row_nc[3] == row_vc[3]) and
                                      (row_nc[4] == row_vc[4]) and (row_nc[9] == row_vc[9]) and (
                                              row_nc[10] == row_vc[10]) and (row_nc[15] == row_vc[15])):
                                    flag_trovato = 1
                                    break

                    if not (flag_trovato):
                        # se arrivi qui non hai trovato una corrispondenza allora scrivi la riga e colora verde
                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).value = row_nc[0]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).value = row_nc[1]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).value = row_nc[2]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).value = row_nc[3]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).value = row_nc[4]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).value = row_nc[5]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).value = row_nc[6]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).value = row_nc[7]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).value = row_nc[8]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_nc[9]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_nc[10]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).value = row_nc[11]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).value = row_nc[12]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).value = row_nc[13]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).value = row_nc[14]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).value = row_nc[15]

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).fill = green_background

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).font = black_font

                        RIGA_INIZIALE = RIGA_INIZIALE + 1
                        # print("cambia colore di tutte le celle in verde")

            flag_trovato = 0

            for row_vc in vecchia_commessa:
                if row_vc[15] != '':
                    for row_nc in new_rows_by_key.get(tuple(row_vc[:5]) + (row_vc[15],), ()):
                        if row_nc[15] != '':
                                if ((row_nc[0] == row_vc[0]) and (row_nc[1] == row_vc[1]) and (
                                        row_nc[2] == row_vc[2]) and
                                        (row_nc[3] == row_vc[3]) and (row_nc[4] == row_vc[4]) and (
                                                row_nc[15] == row_vc[15])):
                                    flag_trovato = 1
                                    break

                    if not (flag_trovato):
                        # se arrivi qui non hai trovato una corrispondenza allora scrivi la riga e colora rosso
                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).value = row_vc[0]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).value = row_vc[1]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).value = row_vc[2]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).value = row_vc[3]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).value = row_vc[4]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).value = row_vc[5]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).value = row_vc[6]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).value = row_vc[7]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).value = row_vc[8]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_vc[9]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_vc[10]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).value = row_vc[11]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).value = row_vc[12]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).value = row_vc[13]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).value = row_vc[14]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).value = row_vc[15]

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).fill = red_background

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).font = black_font

                        RIGA_INIZIALE = RIGA_INIZIALE + 1
                        # print("cambia colore di tutte le celle in rosso")
                flag_trovato = 0

            if RIGA_INIZIALE > 4:
                wb_sheet.cell(row=1, column=6).value = nome_commessa
                wb_sheet.cell(row=2, column=6).value = data_modifica
            finish_change_report(fname_1, destination, wb, wb_sheet, fname_3,
                                 templates, version, RIGA_INIZIALE > 4, repaired)
            print("completato!")
        else:
            save_initial_history(fname_1, destination, fname_3, templates)
            print("Prima versione archiviata.")
