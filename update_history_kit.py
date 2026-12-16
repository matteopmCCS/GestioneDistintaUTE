from pathlib import Path

from storico_distinta import KIT_HISTORY_DIRECTORY, history_paths, save_history_version
from workbook_name import WORKBOOK_NAME


def update_history_kit(kit):
    folder = Path(kit)
    stem = f"{Path(WORKBOOK_NAME).stem}_{kit}"
    _, destination, _ = history_paths(folder / KIT_HISTORY_DIRECTORY, stem)
    save_history_version(folder / f"{stem}.xlsx", destination)
