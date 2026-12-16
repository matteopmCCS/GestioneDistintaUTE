"""Modelli UTE letti una volta per elaborazione, anche su condivisioni di rete."""

from dataclasses import dataclass
from io import BytesIO
import json
from pathlib import Path

from openpyxl import load_workbook

TEMPLATE_DIRECTORY = Path(
    r"\\ccesrv00\Progettazione Elettrica\Commesse\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA"
)
TEMPLATE_PATH = TEMPLATE_DIRECTORY / "Modello_Distinta_Posizioni.xlsx"
REPORT_TEMPLATE_PATH = TEMPLATE_DIRECTORY / "Commessa_Distinta_Articoli_Posizioni_Template.xlsx"


@dataclass
class Templates:
    model: bytes
    report: bytes
    locations: dict

    def new_model(self):
        return load_workbook(BytesIO(self.model))

    def new_report(self):
        return load_workbook(BytesIO(self.report))


def load_templates(directory=TEMPLATE_DIRECTORY):
    directory = Path(directory)
    model = directory / TEMPLATE_PATH.name
    report = directory / REPORT_TEMPLATE_PATH.name
    mapping = directory / "luoghi.json"
    if not mapping.is_file():
        mapping = TEMPLATE_DIRECTORY / "luoghi.json"
    for path in (model, report, mapping):
        if not path.is_file():
            raise FileNotFoundError(f"File richiesto non raggiungibile: {path}")
    print(f"Mappatura luoghi: {mapping}")
    with mapping.open() as stream:
        locations = json.load(stream)
    return Templates(model.read_bytes(), report.read_bytes(), locations)
