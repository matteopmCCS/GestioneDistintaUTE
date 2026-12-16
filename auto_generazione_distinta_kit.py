import os
import shutil
from utility import *
from template_paths import load_templates
from shutil import copyfile
import csv
import re
import create_pdf as pdf

def auto_generazione_distinta_kit(templates=None):
    templates = templates or load_templates()
    print("\nGenerazione distinta kit in corso...")

    RIGA_INIZIALE = 4
    RIGA_INIZIALE_COPY = 4
    RIGA_INIZIALE_XLSX = 4
    RIGA_INIZIALE_CSV = 2

    fname = 'CCS_Distinta articoli Posizioni.xlsx'

    excel_structure_commessa = read_rows(fname)
    name_commessa = excel_structure_commessa[0][5]
    data_creazione = excel_structure_commessa[1][5]

    rows_by_kit = {}
    for row in excel_structure_commessa:
        kit = row[15]
        if kit not in ("", "Kit"):
            rows_by_kit.setdefault(kit, []).append(row)

    json_data = templates.locations

    # creo cartelle per ogni kit presente
    for k in rows_by_kit:
        if not (os.path.exists(""+k)):
            os.mkdir(""+k)
            os.mkdir(k+"/COMPOSIZIONE_DISTINTE")
            os.mkdir(k+"/NAVISION")
            os.mkdir(k+"/STORICO_DISTINTE")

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

        for element in json_data:
            # Contatori riga iniziale
            write_row_pulpito = RIGA_INIZIALE
            write_row_quadro = RIGA_INIZIALE
            write_row_elettromeccanica = RIGA_INIZIALE
            write_row_repitching = RIGA_INIZIALE
            write_row_bordo_moduli = RIGA_INIZIALE
            write_row_error = RIGA_INIZIALE
            flag_elmininazione = 0

            print("\nAnalisi " + element+ " ("+kit+")")

            # Creazione xlsx
            output_name_file = kit+'/COMPOSIZIONE_DISTINTE/'+ kit + '_Distinta_Articoli_Posizioni_' + element + '.xlsx'

            luogo = json_data[element]

            wb = templates.new_model()
            # Get the current Active Sheet
            ws = wb.active

            ws.cell(row=1, column=6).value = kit
            ws.cell(row=2, column=6).value = data_creazione

            # Creazione csv
            output_name_file_csv_nav = kit+'/NAVISION/'+ kit + '_' + luogo[2] + '_' + element + '.csv'
            # print(output_name_file_csv_nav)

            csv_temporary = output_name_file_csv_nav + '.tmp'
            with open(csv_temporary, 'w', newline='') as file:
                writer = csv.writer(file, delimiter=";")
                writer.writerow(["Pag", "Codice Articolo", "", "", "Descrizione", "Um", "Qtà", "", "N Ordine"])
                header_size = file.tell()

                for row_index, row in enumerate(kit_rows, start=1):
                    if row_index == 1 or row_index % 1000 == 0:
                        print(f"  Kit {kit}, {element}: righe {row_index}/{len(kit_rows)}", flush=True)
                    if luogo[0] == "M29":
                        if (row[3] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '') and not (
                                ' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3]) \
                                and not (' ' in row[9]) and not (' ' in row[10]) and (
                                (row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1])) and (
                                is_valid_article_number(row[0])) \
                                and (is_valid_quantity(row[9])):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_pulpito, column=1).value = row[0]
                            ws.cell(row=write_row_pulpito, column=2).value = row[1]
                            ws.cell(row=write_row_pulpito, column=3).value = row[2]
                            ws.cell(row=write_row_pulpito, column=4).value = row[3]
                            ws.cell(row=write_row_pulpito, column=5).value = row[4]
                            ws.cell(row=write_row_pulpito, column=6).value = row[5]
                            ws.cell(row=write_row_pulpito, column=7).value = row[6]
                            ws.cell(row=write_row_pulpito, column=8).value = row[7]
                            ws.cell(row=write_row_pulpito, column=9).value = row[8]
                            ws.cell(row=write_row_pulpito, column=10).value = row[9]
                            ws.cell(row=write_row_pulpito, column=11).value = row[10]
                            ws.cell(row=write_row_pulpito, column=12).value = row[11]
                            ws.cell(row=write_row_pulpito, column=13).value = row[12]
                            ws.cell(row=write_row_pulpito, column=14).value = row[13]
                            ws.cell(row=write_row_pulpito, column=15).value = row[14]
                            ws.cell(row=write_row_pulpito, column=16).value = row[15]

                            write_row_pulpito = write_row_pulpito + 1

                            # Write csv
                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])

                    elif luogo[0] == "C":
                        if (row[3][0:1] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '') and not (
                                ' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3]) \
                                and not (' ' in row[9]) and not (' ' in row[10]) and (
                                (row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1])) and (
                                is_valid_article_number(row[0])) \
                                and (is_valid_quantity(row[9])):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_quadro, column=1).value = row[0]
                            ws.cell(row=write_row_quadro, column=2).value = row[1]
                            ws.cell(row=write_row_quadro, column=3).value = row[2]
                            ws.cell(row=write_row_quadro, column=4).value = row[3]
                            ws.cell(row=write_row_quadro, column=5).value = row[4]
                            ws.cell(row=write_row_quadro, column=6).value = row[5]
                            ws.cell(row=write_row_quadro, column=7).value = row[6]
                            ws.cell(row=write_row_quadro, column=8).value = row[7]
                            ws.cell(row=write_row_quadro, column=9).value = row[8]
                            ws.cell(row=write_row_quadro, column=10).value = row[9]
                            ws.cell(row=write_row_quadro, column=11).value = row[10]
                            ws.cell(row=write_row_quadro, column=12).value = row[11]
                            ws.cell(row=write_row_quadro, column=13).value = row[12]
                            ws.cell(row=write_row_quadro, column=14).value = row[13]
                            ws.cell(row=write_row_quadro, column=15).value = row[14]
                            ws.cell(row=write_row_quadro, column=16).value = row[15]

                            write_row_quadro = write_row_quadro + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == ".E":
                        if (row[3][-2:] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '') and not (
                                ' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3]) \
                                and not (' ' in row[9]) and not (' ' in row[10]) and (
                                (row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1])) and (
                                is_valid_article_number(row[0])) \
                                and (is_valid_quantity(row[9])):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_elettromeccanica, column=1).value = row[0]
                            ws.cell(row=write_row_elettromeccanica, column=2).value = row[1]
                            ws.cell(row=write_row_elettromeccanica, column=3).value = row[2]
                            ws.cell(row=write_row_elettromeccanica, column=4).value = row[3]
                            ws.cell(row=write_row_elettromeccanica, column=5).value = row[4]
                            ws.cell(row=write_row_elettromeccanica, column=6).value = row[5]
                            ws.cell(row=write_row_elettromeccanica, column=7).value = row[6]
                            ws.cell(row=write_row_elettromeccanica, column=8).value = row[7]
                            ws.cell(row=write_row_elettromeccanica, column=9).value = row[8]
                            ws.cell(row=write_row_elettromeccanica, column=10).value = row[9]
                            ws.cell(row=write_row_elettromeccanica, column=11).value = row[10]
                            ws.cell(row=write_row_elettromeccanica, column=12).value = row[11]
                            ws.cell(row=write_row_elettromeccanica, column=13).value = row[12]
                            ws.cell(row=write_row_elettromeccanica, column=14).value = row[13]
                            ws.cell(row=write_row_elettromeccanica, column=15).value = row[14]
                            ws.cell(row=write_row_elettromeccanica, column=16).value = row[15]

                            write_row_elettromeccanica = write_row_elettromeccanica + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == ".R":
                        if (row[3][-2:] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '') and not (
                                ' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3]) \
                                and not (' ' in row[9]) and not (' ' in row[10]) and (
                                (row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1])) and (
                                is_valid_article_number(row[0])) \
                                and (is_valid_quantity(row[9])):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_repitching, column=1).value = row[0]
                            ws.cell(row=write_row_repitching, column=1).value = row[0]
                            ws.cell(row=write_row_repitching, column=2).value = row[1]
                            ws.cell(row=write_row_repitching, column=3).value = row[2]
                            ws.cell(row=write_row_repitching, column=4).value = row[3]
                            ws.cell(row=write_row_repitching, column=5).value = row[4]
                            ws.cell(row=write_row_repitching, column=6).value = row[5]
                            ws.cell(row=write_row_repitching, column=7).value = row[6]
                            ws.cell(row=write_row_repitching, column=8).value = row[7]
                            ws.cell(row=write_row_repitching, column=9).value = row[8]
                            ws.cell(row=write_row_repitching, column=10).value = row[9]
                            ws.cell(row=write_row_repitching, column=11).value = row[10]
                            ws.cell(row=write_row_repitching, column=12).value = row[11]
                            ws.cell(row=write_row_repitching, column=13).value = row[12]
                            ws.cell(row=write_row_repitching, column=14).value = row[13]
                            ws.cell(row=write_row_repitching, column=15).value = row[14]
                            ws.cell(row=write_row_repitching, column=16).value = row[15]

                            write_row_repitching = write_row_repitching + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == "BM":
                        if (row[3] == luogo[0] or (
                                row[3][0:1] == luogo[1] and row[3][-2:] != ".E" and row[3][-2:] != ".R" and row[
                            3] != "M29")) and (row[4] != '') and (row[5] != '') and (row[2] != '') \
                                and not (' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3]) and not (
                                ' ' in row[9]) and not (' ' in row[10]) and (
                                (row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1])) and (
                                is_valid_article_number(row[0])) \
                                and (is_valid_quantity(row[9])):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_bordo_moduli, column=1).value = row[0]
                            ws.cell(row=write_row_bordo_moduli, column=1).value = row[0]
                            ws.cell(row=write_row_bordo_moduli, column=2).value = row[1]
                            ws.cell(row=write_row_bordo_moduli, column=3).value = row[2]
                            ws.cell(row=write_row_bordo_moduli, column=4).value = row[3]
                            ws.cell(row=write_row_bordo_moduli, column=5).value = row[4]
                            ws.cell(row=write_row_bordo_moduli, column=6).value = row[5]
                            ws.cell(row=write_row_bordo_moduli, column=7).value = row[6]
                            ws.cell(row=write_row_bordo_moduli, column=8).value = row[7]
                            ws.cell(row=write_row_bordo_moduli, column=9).value = row[8]
                            ws.cell(row=write_row_bordo_moduli, column=10).value = row[9]
                            ws.cell(row=write_row_bordo_moduli, column=11).value = row[10]
                            ws.cell(row=write_row_bordo_moduli, column=12).value = row[11]
                            ws.cell(row=write_row_bordo_moduli, column=13).value = row[12]
                            ws.cell(row=write_row_bordo_moduli, column=14).value = row[13]
                            ws.cell(row=write_row_bordo_moduli, column=15).value = row[14]
                            ws.cell(row=write_row_bordo_moduli, column=16).value = row[15]

                            write_row_bordo_moduli = write_row_bordo_moduli + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == "ERROR":
                        if ((row[3] != "M29") and (row[3][0:1] != 'C') and (row[3][-2:] != ".E") and (row[3][-2:] != ".R")\
                                and (row[3] != "BM") and (row[3][0:1] != "M")) \
                                or ((row[3] == "M29") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][0:1] == "C") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][-2:] == ".E") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][-2:] == ".R") and (row[4] == '' or row[5] == '')) \
                                or ((row[3] == "BM") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][0:1] == "M" and row[3][-2:] != ".E" and row[3][-2:] != ".R" and row[
                            3] != "M29") and (row[4] == '' or row[5] == '' or row[2] == '')) \
                                or (' ' in row[0]) or (' ' in row[2]) or (' ' in row[3]) or (' ' in row[9]) or (
                                ' ' in row[10]) \
                                or not ((row[2] == "PLC") or (row[0] in row[1])) \
                                or (not is_valid_article_number(row[0])) \
                                or (not is_valid_quantity(row[9])) \
                                or (row[14] == "X"):
                                if row[4] not in ("Nome progetto", "Data odierna", "Cod. articolo"):
                                    for column, value in enumerate(row, start=1):
                                        ws.cell(row=write_row_error, column=column, value=value)
                                    write_row_error += 1

                # Eliminazione dei file xslx se sono stati generati vuoti

                if (ws.cell(row=RIGA_INIZIALE_XLSX, column=1).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=2).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=3).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=4).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=5).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=6).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=7).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=8).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=9).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=10).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=11).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=12).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=13).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=14).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=15).value == None) and \
                        (ws.cell(row=RIGA_INIZIALE_XLSX, column=16).value == None):
                    flag_elmininazione = 1

                if flag_elmininazione:
                    namefile = 'KIT/COMPOSIZIONE_DISTINTE/' +kit+"/"+ kit + '_Distinta_Articoli_Posizioni_' + element + '.pdf'
                    if(os.path.isfile(namefile)):
                        os.remove(namefile)
                    wb.close()
                    Path(output_name_file).unlink(missing_ok=True)
                    print("File .xlsx non generato per assenza di componenti")
                else:
                    save_workbook_atomic(wb, output_name_file)
                    if element != "errori":
                        pdf.create_pdf(output_name_file, wb.worksheets[0])
                        print("Creazione del file .pdf completata")
                    wb.close()
                    print("Creazione del file .xlsx completata")

                has_data = file.tell() > header_size
            os.replace(csv_temporary, output_name_file_csv_nav)
            if not has_data:
                os.remove(output_name_file_csv_nav)
                print("File .csv non generato per assenza di componenti")
            else:
                print("Creazione del file .csv completata")

        if os.path.isfile(kit + '/NAVISION/' + kit + '__errori.csv'):
                os.remove(kit + '/NAVISION/' + kit + '__errori.csv')

    print("\nGenerazione distinta completata!")
