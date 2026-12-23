"""Verifiche UTE con file temporanei e senza Excel COM."""

from contextlib import redirect_stdout
from io import StringIO
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from full_history import update_history
from main import run_pipeline
from path_preferences import load_paths, save_path
from template_paths import REPORT_TEMPLATE_PATH, TEMPLATE_PATH
from utility import clear_workbook_caches
from workbook_name import WORKBOOK_NAME, resolve_workbook


HEADERS = ["Pag.", "Nome (SEF)", "Funzione", "Luogo", "Cod. articolo", "Descrizione",
           "Tipo", "N°Ordine", "Marca", "Qtà", "Lungh.mt", "Motore", "Type",
           "Qtà effettiva", "Obsoleto", "Kit"]


def article(sef="8RN7", kit=None, qty=1, code="A"):
    return [sef[0], sef, "GEN", "M29", code, "Componente", "", "N", "", qty,
            "", "", "", qty, "", kit]


def write_book(path, *rows):
    book = Workbook()
    sheet = book.active
    sheet.title = "0"
    sheet.append([None] * 4 + ["Nome progetto", "T01"])
    sheet.append([None] * 4 + ["Data odierna", "12/01/2026"])
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    book.save(path)
    book.close()


class DistintaTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.addCleanup(clear_workbook_caches)
        self.folder = Path(temp.name)
        self.input = self.folder / WORKBOOK_NAME
        self.models = self.folder / "modelli"
        self.models.mkdir()
        for model in (TEMPLATE_PATH, REPORT_TEMPLATE_PATH):
            write_book(self.models / model.name)
        self.log = self.folder / "LogModifiche.log"
        write_book(self.input, article(), article("8RN8", "K1"))
        output = redirect_stdout(StringIO())
        output.__enter__()
        self.addCleanup(output.__exit__, None, None, None)

    @patch("auto_generazione_distinta.preview")
    def test_removed_kit_history(self, preview):
        def generate(*rows):
            write_book(self.input, *rows)
            run_pipeline(self.input, template_directory=self.models)

        kit = self.folder / "K1"
        report = kit / "MODIFICHE_DISTINTA_K1.xlsx"
        history = kit / "STORICO_DISTINTE_KIT"
        first = article(kit="K1")
        second = article("8RN8", "K1")
        generate(first)
        generate(first, second)
        exports = {p: p.read_bytes() for p in kit.rglob("*")
                   if p.is_file() and p != report and history not in p.parents}
        generate()
        for p, content in exports.items():
            self.assertEqual(p.read_bytes(), content)
        book = load_workbook(report)
        self.assertEqual(book.sheetnames, ["0", "1", "2"])
        self.assertEqual(book.active.title, "2")
        self.assertEqual(book["1"]["B4"].value, "8RN8")
        self.assertEqual([book.active[f"B{i}"].value for i in (4, 5)], ["8RN7", "8RN8"])
        for row in book.active.iter_rows(min_row=4, max_row=5, max_col=16):
            self.assertTrue(all(c.fill.fgColor.rgb == "00FF0000" for c in row))
        book.close()
        saved = report.read_bytes()
        generate()
        self.assertEqual(report.read_bytes(), saved)
        self.assertEqual(len(list(history.glob("*.xlsx"))), 3)
        generate(first)
        book = load_workbook(report)
        self.assertEqual(book.active.title, "3")
        self.assertEqual(book.active["B4"].fill.fgColor.rgb, "008FBC8F")
        book.close()
        generate(article())
        book = load_workbook(report)
        self.assertEqual(book.active.title, "4")
        self.assertEqual(book.active["B4"].fill.fgColor.rgb, "00FF0000")
        book.close()

    @patch("auto_generazione_distinta.preview")
    def test_duplicate_errors_by_scope(self, preview):
        rows = [article(), article(kit="K1"), article(kit="K2")]
        write_book(self.input, *rows, article(), article(kit="K1", qty=3))
        run_pipeline(self.input, template_directory=self.models)
        def errors(name):
            root = self.folder if name == "T01" else self.folder / name
            return root / "COMPOSIZIONE_DISTINTE" / f"{name}_Distinta_Articoli_Posizioni_errori.xlsx"

        for name, qty in (("T01", "1"), ("K1", "3")):
            book = load_workbook(errors(name))
            self.assertEqual(book.active.max_row, 4)
            self.assertEqual(book.active["J4"].value, qty)
            self.assertIn("duplicata", book.active["E4"].comment.text)
            book.close()
        self.assertFalse(errors("K2").exists())
        write_book(self.input, *rows)
        run_pipeline(self.input, template_directory=self.models)
        self.assertFalse(any(errors(name).exists() for name in ("T01", "K1", "K2")))

    @patch("auto_generazione_distinta.preview")
    def test_invalid_history_and_colors(self, preview):
        for qty, length, kind in [("ND", "ND", "A"), ("2", "", "A"),
                                  ("3", "", "A"), ("03", "", "B")]:
            rows = [article(kit=kit, qty=qty) for kit in (None, "K1")]
            for row in rows:
                row[10], row[12] = length, kind
            write_book(self.input, *rows)
            run_pipeline(self.input, template_directory=self.models)
        reports = list(self.folder.rglob("MODIFICHE*.xlsx"))
        self.assertEqual(len(reports), 2)
        for report in reports:
            book = load_workbook(report)
            self.assertEqual(book.sheetnames, ["0", "1", "2", "3"])
            self.assertEqual(book["1"]["J4"].value, "2 (ND)")
            self.assertIsNone(book["2"]["K4"].fill.patternType)
            self.assertEqual(book["3"]["M4"].fill.fgColor.rgb, "00FF9900")
            self.assertIsNone(book["3"]["N4"].fill.patternType)
            book.close()

    @patch("auto_generazione_distinta.preview")
    def test_duplicate_matching_and_number_formats(self, preview):
        for quantities in [(2, 3), (3, 2), ("02", 4), (4,), (4, 4)]:
            rows = [article(kit=kit, qty=q) for kit in (None, "K1") for q in quantities]
            for row in rows:
                row[10] = "1.5" if quantities[0] == 2 else "1,5"
            write_book(self.input, *rows)
            run_pipeline(self.input, template_directory=self.models)
        reports = list(self.folder.rglob("MODIFICHE*.xlsx"))
        self.assertEqual(len(reports), 2)
        for report in reports:
            book = load_workbook(report)
            self.assertEqual(book.sheetnames, ["0", "1", "2", "3"])
            self.assertEqual(book["1"]["J4"].value, "4 (3)")
            self.assertIsNone(book["1"]["J5"].value)
            self.assertEqual(book["2"]["J4"].fill.fgColor.rgb, "00FF0000")
            self.assertEqual(book["3"]["J4"].fill.fgColor.rgb, "008FBC8F")
            book.close()

    @patch("auto_generazione_distinta.preview")
    def test_export_validation(self, preview):
        invalid = [(0, " 8"), (2, ""), (2, "G EN"), (3, "M 29"), (9, " 2"),
                   (9, "1_0"), (10, "ND"), (10, "-1"), (10, "1 2"), (13, ""),
                   (13, "ND"), (13, "-1"), (13, "0"), (14, " x ")]
        rows = []
        for kit in (None, "K1"):
            for i, (index, value) in enumerate(invalid + [(3, "C1.R"), (3, "C1.E"), (13, "1,5")]):
                row = article(f"8RN{i}", kit, code=f"A{i}")
                row[index] = value
                rows.append(row)
        write_book(self.input, *rows)
        run_pipeline(self.input, template_directory=self.models)
        for folder in (self.folder, self.folder / "K1"):
            errors = next((folder / "COMPOSIZIONE_DISTINTE").glob("*_errori.xlsx"))
            book = load_workbook(errors)
            self.assertEqual(book.active.max_row, len(invalid) + 3)
            for i, (index, _) in enumerate(invalid):
                self.assertIsNotNone(book.active.cell(i+4, index+1).comment)
            book.close()
            files = list((folder / "NAVISION").glob("*.csv"))
            self.assertEqual(len(files), 3)
            self.assertFalse(any("quadro" in p.name for p in files))
            self.assertEqual(sum(len(p.read_text().splitlines()) - 1 for p in files), 3)

    @patch("auto_generazione_distinta.preview")
    def test_rollback_after_kit_failure(self, preview):
        def generate(qty):
            write_book(self.input, article(qty=qty), article(kit="K1", qty=qty))
            run_pipeline(self.input, template_directory=self.models)

        def state():
            return {p: p.read_bytes() for p in self.folder.rglob("*.xlsx")
                    if p.name.startswith("MODIFICHE") or p.parent.name.startswith("STORICO")}

        for q in (1, 2):
            generate(q)
            before = state()
            with patch("full_history.update_history", side_effect=OSError("test")):
                with self.assertRaises(OSError):
                    generate(q+1)
            self.assertEqual(state(), before)

    def test_selection_and_preferences(self):
        self.assertEqual(resolve_workbook(self.folder), self.input)
        self.assertEqual(resolve_workbook(self.input), self.input)
        with self.assertRaises(ValueError):
            resolve_workbook(self.models / TEMPLATE_PATH.name)
        self.input.unlink()
        with self.assertRaises(FileNotFoundError):
            resolve_workbook(self.folder)
        with patch.dict(os.environ, {"LOCALAPPDATA": str(self.folder)}):
            save_path("distinta", str(self.input))
            save_path("modelli", str(self.models))
            self.assertEqual(load_paths(), {"distinta": str(self.input), "modelli": str(self.models)})

    @patch("auto_generazione_distinta.preview")
    def test_pipeline(self, preview):
        phases = []
        cwd = Path.cwd()
        run_pipeline(self.folder, lambda i, n, label: phases.append((i, n)), template_directory=self.models)
        self.assertEqual(phases, [(i, 8) for i in range(1, 9)])
        for root, name in [(self.folder, "T01"), (self.folder / "K1", "K1")]:
            self.assertTrue((root / "NAVISION" / f"{name}_3_pulpito.csv").is_file())
            path = root / "COMPOSIZIONE_DISTINTE" / f"{name}_Distinta_Articoli_Posizioni_pulpito.xlsx"
            self.assertTrue(path.with_suffix(".pdf").is_file())
            book = load_workbook(path)
            self.assertEqual(book.active.max_row, 4)
            self.assertEqual(book.active["B4"].value, "8RN7" if name == "T01" else "8RN8")
            book.close()
        reports = (self.folder / "MODIFICHE_DISTINTA.xlsx",
                   self.folder / "K1/MODIFICHE_DISTINTA_K1.xlsx")
        self.assertTrue(all(not report.exists() for report in reports))
        run_pipeline(self.input, template_directory=self.models)
        self.assertTrue(all(not report.exists() for report in reports))
        self.assertEqual(len(list((self.folder / "STORICO").glob("*.xlsx"))), 1)
        write_book(self.input, article(qty=2), article("8RN8", "K1", 3))
        run_pipeline(self.input, template_directory=self.models)
        self.assertTrue((self.folder / "MODIFICHE_DISTINTA.xlsx").is_file())
        self.assertTrue((self.folder / "K1/MODIFICHE_DISTINTA_K1.xlsx").is_file())
        self.assertEqual(Path.cwd(), cwd)
        self.assertEqual(preview.call_count, 3)
        text = self.log.read_text(encoding="utf-8")
        self.assertIn("Prima esecuzione: creazione cartelle", text)
        self.assertIn("Nessuna modifica rilevata", text)
        self.assertIn("Versioni _0 → _1", text)
        self.assertIn("J (Qtà): 1 → 2", text)
        self.assertIn("Kit 'K1'", text)

    def test_history(self):
        write_book(self.input, article(), article("8RN8"), article("8X", code="B"))
        update_history(self.input)
        write_book(self.input, [], article("9RN8"), article("9RN7", "K2"), article("9Y", code="C"))
        update_history(self.input)
        text = self.log.read_text(encoding="utf-8")
        self.assertIn("Macchina → Kit 'K2' | Articolo 'A' | Riga Excel 4 → 6", text)
        self.assertIn("RIGA AGGIUNTA", text)
        self.assertIn("RIGA RIMOSSA", text)
        self.assertIn("B (Nome (SEF)): '8RN7' → '9RN7'", text)

    @patch("auto_generazione_distinta.preview", side_effect=RuntimeError("Excel"))
    def test_failure(self, preview):
        cwd = Path.cwd()
        with self.assertRaises(RuntimeError):
            run_pipeline(self.input, template_directory=self.models)
        self.assertEqual(Path.cwd(), cwd)
        (self.models / TEMPLATE_PATH.name).unlink()
        with self.assertRaises(FileNotFoundError):
            run_pipeline(self.input, template_directory=self.models)
        preview.assert_called_once()
        self.assertFalse(self.log.exists())
        text = (self.folder / "LogElaborazione.log").read_text(encoding="utf-8")
        self.assertEqual(text.count("ERRORE: elaborazione interrotta"), 2)
        self.assertEqual(text.count("Durata:"), 2)

    def test_duplicates_and_other_archives(self):
        update_history(self.input)
        archive = self.folder / "STORICO"
        (archive / "Altro_90.xlsx").touch()
        write_book(self.input, article(), article("8RN8", "K1"), article(), article())
        update_history(self.input)
        self.assertIn("RIGA AGGIUNTA (2)", self.log.read_text(encoding="utf-8"))
        self.assertTrue((archive / f"{self.input.stem}_1.xlsx").exists())
        write_book(self.input, article("8RN8", "K1"), article())
        update_history(self.input)
        self.assertIn("RIGA RIMOSSA (2)", self.log.read_text(encoding="utf-8"))

    @patch("auto_generazione_distinta.preview")
    def test_log_migration_and_template_folder(self, preview):
        old = self.folder / "Elaborazione_distinta.log"
        old.write_text("Test precedente\n", encoding="utf-8")
        with patch("template_paths.TEMPLATE_DIRECTORY", self.models):
            other = self.folder / "modelli locali"
            other.mkdir()
            for model in self.models.glob("*.xlsx"):
                (other / model.name).write_bytes(model.read_bytes())
            run_pipeline(self.input, template_directory=other)
        self.assertFalse(old.exists())
        log = (self.folder / "LogElaborazione.log").read_text(encoding="utf-8")
        self.assertTrue(log.startswith("Test precedente"))
        self.assertIn(str(other), log)
        self.assertNotIn("luoghi.json", log)
        preview.assert_called_once()

    @patch("auto_generazione_distinta.preview")
    def test_embedded_locations_ignore_external_json(self, preview):
        (self.models / "luoghi.json").write_text("non valido", encoding="utf-8")
        rows = []
        for kit in (None, "K1"):
            for index, location in enumerate(("M29", "BM", "M01", "C01", "M01.E", "M01.R", "M02")):
                row = article(f"8RN{index}", kit, code="A" if index < 6 else "")
                row[3] = location
                rows.append(row)
        write_book(self.input, *rows)
        run_pipeline(self.input, template_directory=self.models)
        for folder, name in ((self.folder, "T01"), (self.folder / "K1", "K1")):
            suffixes = {"1_bordo", "2_quadro", "3_pulpito", "4_elettrom", "5_repitching"}
            self.assertEqual({p.name for p in (folder / "NAVISION").glob("*.csv")},
                             {f"{name}_{suffix}.csv" for suffix in suffixes})
            output = folder / "COMPOSIZIONE_DISTINTE"
            self.assertTrue((output / f"{name}_Distinta_Articoli_Posizioni_errori.xlsx").is_file())
            with (folder / "NAVISION" / f"{name}_1_bordo.csv").open() as stream:
                self.assertEqual(len(stream.readlines()), 3)
        preview.assert_called_once()

    @patch("auto_generazione_distinta.preview")
    def test_selected_logo_on_generated_workbooks(self, preview):
        from io import BytesIO

        from openpyxl.drawing.image import Image
        from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
        from PIL import Image as RasterImage

        def add_logo(path, color):
            png = BytesIO()
            RasterImage.new("RGB", (80, 20), color).save(png, "PNG")
            contents = png.getvalue()
            png.seek(0)
            anchor = TwoCellAnchor(
                editAs="oneCell",
                _from=AnchorMarker(col=1, row=1, colOff=128, rowOff=512),
                to=AnchorMarker(col=3, row=2, colOff=800),
            )
            book = load_workbook(path)
            book.active.add_image(Image(png), anchor)
            book.save(path)
            book.close()
            return contents

        for model in (TEMPLATE_PATH, REPORT_TEMPLATE_PATH):
            add_logo(self.models / model.name, "blue")
        for qty in (1, 2, 3):
            write_book(self.input, article(qty=qty), article("8RN8", "K1", qty),
                       article("8RN9", code=""))
            logo = add_logo(self.input, "red")
            # Riproduce l'ingresso dell'interfaccia, passando il percorso selezionato.
            run_pipeline(self.input, template_directory=self.models)

        self.assertEqual(preview.call_count, 3)
        outputs = [path for path in self.folder.rglob("*.xlsx")
                   if path != self.input and path.parent != self.models]
        self.assertGreater(len(outputs), 10)
        for path in outputs:
            with self.subTest(path=path.relative_to(self.folder)):
                book = load_workbook(path)
                try:
                    for sheet in book.worksheets:
                        self.assertEqual(len(sheet._images), 1)
                        image, = sheet._images
                        self.assertEqual(image.anchor.editAs, "oneCell")
                        self.assertEqual(image.anchor._from.col, 1)
                        self.assertEqual(image.anchor._from.row, 1)
                        self.assertEqual(image.anchor._from.colOff, 128)
                        self.assertEqual(image.anchor._from.rowOff, 512)
                        self.assertEqual(image.anchor.to.col, 3)
                        self.assertEqual(image.anchor.to.row, 2)
                        self.assertEqual(image.anchor.to.colOff, 800)
                        self.assertEqual(image._data(), logo)
                finally:
                    book.close()

    @patch("auto_generazione_distinta.preview")
    def test_synchronized_machine_and_kit_versions(self, preview):
        template = self.models / REPORT_TEMPLATE_PATH.name
        model = load_workbook(template)
        model.active["A1"] = "Foglio iniziale"
        prepared = model.copy_worksheet(model.active)
        prepared.title = "1"
        prepared["A1"] = "Foglio predisposto"
        prepared.column_dimensions["P"].width = 28
        prepared.freeze_panes = "A4"
        model.save(template)
        model.close()
        stem = self.input.stem
        scopes = [
            (self.folder, stem, "MODIFICHE_DISTINTA.xlsx"),
            (self.folder / "K1", f"{stem}_K1", "MODIFICHE_DISTINTA_K1.xlsx"),
            (self.folder / "K2", f"{stem}_K2", "MODIFICHE_DISTINTA_K2.xlsx"),
        ]

        def verify(scope, quantities, first_version=0):
            folder, basename, report_name = scope
            expected = range(first_version, first_version + len(quantities))
            snapshots = folder / ("STORICO_DISTINTE_MACCHINA" if folder == self.folder else "STORICO_DISTINTE_KIT")
            self.assertEqual({p.name for p in snapshots.glob("*.xlsx")},
                             {f"{basename}_{version}.xlsx" for version in expected})
            report = folder / report_name
            if len(quantities) == 1:
                self.assertFalse(report.exists())
                return
            book = load_workbook(report)
            try:
                titles = [str(version) for version in expected]
                self.assertEqual(book.sheetnames, titles)
                self.assertEqual(book.active.title, titles[-1])
                self.assertEqual([ws.title for ws in book if ws.sheet_view.tabSelected], [titles[-1]])
                self.assertEqual(book["1"]["A1"].value, "Foglio predisposto")
                self.assertEqual(book["1"].column_dimensions["P"].width, 28)
                self.assertEqual(book["1"].freeze_panes, "A4")
                self.assertIsNone(book["0"]["J4"].value)
                for version, (old, new) in zip(list(expected)[1:], zip(quantities, quantities[1:])):
                    sheet = book[str(version)]
                    self.assertEqual(sheet["J4"].value, f"{new} ({old})")
                    self.assertEqual(sheet["A1"].value, "Foglio predisposto")
                    self.assertIsNone(sheet["J5"].value)
            finally:
                book.close()

        for machine, kit in ((1, 1), (2, 1), (2, 2), (3, 3), (4, 4), (4, 4)):
            write_book(self.input, article(qty=machine), article("8RN8", "K1", kit),
                       article("8RN9", "K2", 7))
            run_pipeline(self.input, template_directory=self.models)
            if (machine, kit) == (1, 1):
                for scope in scopes:
                    verify(scope, [1])
                    folder = scope[0]
                    target = "STORICO_DISTINTE_MACCHINA" if folder == self.folder else "STORICO_DISTINTE_KIT"
                    (folder / target).rename(folder / "STORICO_DISTINTE")
                kit_folder, _, report_name = scopes[1]
                # Un report già creato con il vecchio modello ha solo il foglio 0.
                kit_report = kit_folder / report_name
                book = load_workbook(template)
                book.remove(book["1"])
                book.save(kit_report)
                book.close()
            if (machine, kit) == (2, 2):
                # Simula una versione creata dal vecchio programma usando tutta la distinta.
                snapshot = scopes[1][0] / "STORICO_DISTINTE_KIT" / f"{stem}_K1_1.xlsx"
                snapshot.write_bytes(self.input.read_bytes())
            if (machine, kit) == (3, 3):
                # Riproduce il vecchio report: 1, 1 precedente, 2.
                for folder, _, report_name in scopes[:2]:
                    report = folder / report_name
                    book = load_workbook(report)
                    book["0"].title = "1 precedente"
                    book.move_sheet("1 precedente", offset=1)
                    self.assertEqual(book.sheetnames, ["1", "1 precedente", "2"])
                    book.save(report)
                    book.close()

        verify(scopes[0], [1, 2, 3, 4])
        verify(scopes[1], [1, 2, 3, 4])
        verify(scopes[2], [7])
        for folder, _, _ in scopes:
            self.assertFalse((folder / "STORICO_DISTINTE").exists())
        snapshot = scopes[1][0] / "STORICO_DISTINTE_KIT" / f"{stem}_K1_2.xlsx"
        book = load_workbook(snapshot)
        try:
            self.assertEqual(book.active["P4"].value, "K1")
            self.assertIsNone(book.active["P5"].value)
        finally:
            book.close()

    def test_find_latest_when_both_history_folders_exist(self):
        from storico_distinta import history_paths

        old = self.folder / "STORICO_DISTINTE"
        new = self.folder / "STORICO_DISTINTE_MACCHINA"
        old.mkdir()
        new.mkdir()
        stem = self.input.stem
        latest = old / f"{stem}_12.xlsx"
        latest.touch()
        (new / f"{stem}_9.xlsx").touch()
        self.assertEqual(history_paths(new, stem), (latest, new / f"{stem}_13.xlsx", 13))
        self.assertTrue(latest.is_file())

    def test_new_change_sheet_resets_colors_on_empty_cells(self):
        from openpyxl.styles import PatternFill

        from storico_distinta import open_change_report
        from template_paths import load_templates

        template_path = self.models / REPORT_TEMPLATE_PATH.name
        model = load_workbook(template_path)
        prepared = model.copy_worksheet(model["0"])
        prepared.title = "1"
        prepared["K8"].fill = PatternFill("solid", fgColor="FFDDEEFF")
        model.save(template_path)
        model.close()

        report_path = self.folder / "MODIFICHE_DISTINTA.xlsx"
        report = load_workbook(template_path)
        sheet = report["1"]
        sheet["E8"] = "Articolo rimosso"
        for coordinate in ("E8", "K8", "P8"):
            sheet[coordinate].fill = PatternFill("solid", fgColor="FFFF0000")
        report.save(report_path)
        report.close()

        report, new_sheet = open_change_report(report_path, load_templates(self.models), 2)
        try:
            self.assertIsNone(new_sheet["E8"].value)
            self.assertIsNone(new_sheet["E8"].fill.patternType)
            self.assertIsNone(new_sheet["K8"].value)
            self.assertEqual(new_sheet["K8"].fill.fgColor.rgb, "FFDDEEFF")
            self.assertIsNone(new_sheet["P8"].fill.patternType)
            self.assertEqual(report["1"]["K8"].fill.fgColor.rgb, "FFFF0000")
        finally:
            report.close()
