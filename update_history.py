from pathlib import Path

from storico_distinta import MACHINE_HISTORY_DIRECTORY, history_paths, save_history_version
from workbook_name import WORKBOOK_NAME


def update_history():
    source = Path(WORKBOOK_NAME)
    _, destination, _ = history_paths(MACHINE_HISTORY_DIRECTORY, source.stem)
    save_history_version(source, destination)
