"""Modelli UTE letti una volta per elaborazione, anche su condivisioni di rete."""

from copy import deepcopy
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.drawing.image import Image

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


def _anchor_position(anchor):
    if hasattr(anchor, "_from"):
        return anchor._from.col, anchor._from.row
    if hasattr(anchor, "pos"):
        return anchor.pos.x, anchor.pos.y, "absolute"
    return anchor


@dataclass
class Templates:
    model: bytes
    report: bytes
    source_images: tuple = ()

    def read_source_images(self, path):
        # La distinta senza disegni resta sul percorso di lettura in streaming.
        with ZipFile(path) as archive:
            if not any(name.startswith("xl/drawings/") for name in archive.namelist()):
                self.source_images = ()
                return
        workbook = load_workbook(path)
        try:
            images = next((sheet._images for sheet in workbook.worksheets if sheet._images), ())
            self.source_images = tuple((image._data(), image.anchor) for image in images)
        finally:
            workbook.close()

    def apply_source_images(self, workbook, *, sheets=None):
        if not self.source_images:
            return workbook
        positions = {_anchor_position(anchor) for _, anchor in self.source_images}
        for sheet in workbook.worksheets if sheets is None else sheets:
            # Sostituisce le immagini del modello che occupano la stessa posizione.
            sheet._images[:] = [
                image for image in sheet._images if _anchor_position(image.anchor) not in positions
            ]
            for data, anchor in self.source_images:
                sheet.add_image(Image(BytesIO(data)), deepcopy(anchor))
        return workbook

    def new_model(self):
        return self.apply_source_images(load_workbook(BytesIO(self.model)))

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
