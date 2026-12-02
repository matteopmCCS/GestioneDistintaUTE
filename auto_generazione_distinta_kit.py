from pathlib import Path
from shutil import copyfile

from generazione_luoghi import genera_distinte_per_luogo, salva_distinta
from utility import get_structure_from_xlsx


def auto_generazione_distinta_kit():
    print("\nGenerazione distinta kit in corso...")

    rows = get_structure_from_xlsx("CCS_Distinta articoli Posizioni.xlsx")
    date = rows[1][5]
    rows_by_kit = {}
    for row in rows[3:]:
        kit = row[15]
        if kit not in ("", "Kit"):
            rows_by_kit.setdefault(kit, []).append(row)

    for kit, kit_rows in rows_by_kit.items():
        print(f"\nAnalisi kit: {kit}")
        kit_dir = Path(kit)
        composition_dir = kit_dir / "COMPOSIZIONE_DISTINTE"
        navision_dir = kit_dir / "NAVISION"
        for directory in (composition_dir, navision_dir, kit_dir / "STORICO_DISTINTE"):
            directory.mkdir(parents=True, exist_ok=True)

        kit_workbook = kit_dir / f"CCS_Distinta articoli Posizioni_{kit}.xlsx"
        salva_distinta(kit_workbook, kit, date, kit_rows)
        copyfile(kit_workbook, composition_dir / f"{kit}_Distinta_Articoli_Posizioni.xlsx")
        genera_distinte_per_luogo(kit_rows, kit, date, composition_dir, navision_dir, kit=True)

    print("\nGenerazione distinta kit completata!")
