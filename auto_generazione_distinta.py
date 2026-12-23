import os
import shutil
from pathlib import Path

from utility import read_rows, removeKit
from template_paths import load_templates
from esportazione import esporta


def preview():
    import pythoncom
    import win32com.client

    fname = 'CCS_Distinta articoli Posizioni.xlsx'
    pythoncom.CoInitialize()
    excel_app = None
    excel_book = None
    try:
        excel_app = win32com.client.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_book = excel_app.Workbooks.Open(str(Path(fname).resolve()))
        excel_book.Save()
    finally:
        try:
            if excel_book is not None:
                excel_book.Close(SaveChanges=False)
        finally:
            try:
                if excel_app is not None:
                    excel_app.Quit()
            finally:
                pythoncom.CoUninitialize()

def auto_generazione_distinta(templates=None):
    templates = templates or load_templates()
    print("Generazione distinta in corso...")

    fname = 'CCS_Distinta articoli Posizioni.xlsx'

    excel_structure_commessa = read_rows(fname)

    name_commessa_entire = excel_structure_commessa[0][5]
    name_commessa = name_commessa_entire.split("_")[0]
    data_creazione = excel_structure_commessa[1][5]

    move = False
    dir = []
    if not (os.path.exists("COMPOSIZIONE_DISTINTE")):
        os.mkdir("COMPOSIZIONE_DISTINTE")
    else:
        dir = os.listdir("COMPOSIZIONE_DISTINTE")
        if len(dir) != 0:
            for d in dir:
                p = os.path.join("COMPOSIZIONE_DISTINTE/", d)
                if name_commessa not in d and os.path.isfile(p):
                    move = True
    if move == True:
        if not (os.path.exists("COMPOSIZIONE_DISTINTE/OLD")):
            os.mkdir("COMPOSIZIONE_DISTINTE/OLD")
        source = "COMPOSIZIONE_DISTINTE"
        dest = "COMPOSIZIONE_DISTINTE/OLD"
        for d in dir:
            p = os.path.join("COMPOSIZIONE_DISTINTE/", d)
            if name_commessa not in d and os.path.isfile(p):
                src_path = os.path.join(source, d)
                dst_path = os.path.join(dest, d)
                shutil.move(src_path, dst_path)

    if not (os.path.exists("NAVISION")):
        os.mkdir("NAVISION")
    else:
        dir = os.listdir("NAVISION")
        if len(dir) != 0:
            for d in dir:
                p = os.path.join("NAVISION/", d)
                if name_commessa not in d and os.path.isfile(p):
                    move = True
    if move == True:
        if not (os.path.exists("NAVISION/OLD")):
            os.mkdir("NAVISION/OLD")
        source = "NAVISION"
        dest = "NAVISION/OLD"
        for d in dir:
            p = os.path.join("NAVISION/", d)
            if name_commessa not in d and os.path.isfile(p):
                src_path = os.path.join(source, d)
                dst_path = os.path.join(dest, d)
                shutil.move(src_path, dst_path)

    standard_rows = removeKit(fname, templates)
    rows = (row for row in excel_structure_commessa[3:] if not row[15])
    esporta(rows, templates, name_commessa, data_creazione)
    return standard_rows
