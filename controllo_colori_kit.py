from pathlib import Path

from controllo_colori import highlight_workbook
from utility import get_structure_from_xlsx


def controllo_colori_kit():
    rows = get_structure_from_xlsx("CCS_Distinta articoli Posizioni.xlsx")
    kits = dict.fromkeys(row[15] for row in rows if row[15] not in ("", "Kit"))

    print("")
    for kit in kits:
        print(f"Controllo colori distinta kit {kit} in corso...", end="")
        highlight_workbook(Path(kit) / f"MODIFICHE_DISTINTA_{kit}.xlsx")
        print("completato!")
