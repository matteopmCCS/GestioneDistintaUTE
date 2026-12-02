import shutil
from pathlib import Path

from generazione_luoghi import genera_distinte_per_luogo
from utility import get_structure_from_xlsx, removeKit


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


def auto_generazione_distinta():
    print("Generazione distinta in corso...")

    source = "CCS_Distinta articoli Posizioni.xlsx"
    rows = get_structure_from_xlsx(source)
    name = rows[0][5].split("_")[0]
    date = rows[1][5]

    composition_dir = Path("COMPOSIZIONE_DISTINTE")
    navision_dir = Path("NAVISION")
    for directory in (composition_dir, navision_dir):
        directory.mkdir(exist_ok=True)
        for path in directory.iterdir():
            if path.is_file() and name not in path.name:
                archive = directory / "OLD"
                archive.mkdir(exist_ok=True)
                shutil.move(path, archive / path.name)
    Path("STORICO_DISTINTE").mkdir(exist_ok=True)

    removeKit(source)
    genera_distinte_per_luogo(
        (row for row in rows[3:] if row[15] == ""),
        name, date, composition_dir, navision_dir,
    )

    print("\nGenerazione distinta completata!")
