"""Modelli UTE letti una volta per elaborazione, anche su condivisioni di rete."""

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

TEMPLATE_DIRECTORY = Path(
    r"\\ccesrv00\Progettazione Elettrica\Commesse\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA"
)
TEMPLATE_PATH = TEMPLATE_DIRECTORY / "Modello_Distinta_Posizioni.xlsx"
REPORT_TEMPLATE_PATH = TEMPLATE_DIRECTORY / "Commessa_Distinta_Articoli_Posizioni_Template.xlsx"


# Nome del file → (codice luogo, prefisso alternativo, codice Navision).
LUOGHI = {
    "pulpito": ("M29", "", "3"),
    "bordo": ("BM", "M", "1"),
    "quadro": ("C", "", "2"),
    "elettrom": (".E", "", "4"),
    "repitching": (".R", "", "5"),
    "errori": ("ERROR", "", ""),
}


@dataclass
class Templates:
    model: bytes
    report: bytes

    def new_model(self):
        return load_workbook(BytesIO(self.model))

    def new_report(self):
        return load_workbook(BytesIO(self.report))


def load_templates(directory=TEMPLATE_DIRECTORY):
    directory = Path(directory)
    model = directory / TEMPLATE_PATH.name
    report = directory / REPORT_TEMPLATE_PATH.name
    for path in (model, report):
        if not path.is_file():
            raise FileNotFoundError(f"File richiesto non raggiungibile: {path}")
    return Templates(model.read_bytes(), report.read_bytes())
