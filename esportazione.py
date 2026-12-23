"""Regole comuni alle distinte per luogo di macchina e kit."""
import csv
from decimal import Decimal
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile

from openpyxl.comments import Comment

from create_pdf import create_pdf
from template_paths import LUOGHI
from utility import is_valid_article_number, save_workbook_atomic


def numero(value):
    """Nessuna conversione implicita a zero per celle vuote o non numeriche."""
    if re.fullmatch(r"[+-]?[0-9]+(?:[.,][0-9]+)?", value):
        return Decimal(value.replace(",", "."))
    return None


def destinazione(luogo):
    for nome in ("elettrom", "repitching"):
        if luogo.endswith(LUOGHI[nome][0]):
            return nome
    if luogo == LUOGHI["pulpito"][0]:
        return "pulpito"
    if luogo.startswith(LUOGHI["quadro"][0]):
        return "quadro"
    bordo, prefisso, _ = LUOGHI["bordo"]
    if luogo == bordo or luogo.startswith(prefisso):
        return "bordo"
    return None


def controlli(row, gruppo):
    pagina, sef, funzione, luogo, codice, descrizione = row[:6]
    if not is_valid_article_number(pagina):
        yield 1, "Pagina assente o non valida"
    if funzione != "PLC" and (not sef.strip() or re.sub("[^0-9]", "", pagina) not in sef):
        yield 2, "Nome (SEF) assente o incoerente con la pagina"
    if not funzione:
        yield 3, "Funzione assente"
    if not gruppo:
        yield 4, "Luogo assente o non riconosciuto"
    if not codice.strip():
        yield 5, "Codice articolo assente"
    if not descrizione.strip():
        yield 6, "Descrizione assente"
    for col in (1, 3, 4):
        if any(c.isspace() for c in row[col - 1]):
            yield col, "Spazi non ammessi"
    if not re.fullmatch("[0-9]+", row[9]) or numero(row[9]) <= 0:
        yield 10, "Quantità intera positiva richiesta"
    lunghezza = numero(row[10])
    if row[10] and (lunghezza is None or lunghezza < 0):
        yield 11, "Lunghezza non valida"
    effettiva = numero(row[13])
    if effettiva is None or effettiva <= 0:
        yield 14, "Quantità effettiva positiva richiesta per Navision"
    if row[14].strip().upper() == "X":
        yield 15, "Articolo obsoleto"


def raggruppa(rows):
    gruppi = {nome: [] for nome in LUOGHI}
    viste = set()
    for row in rows:
        gruppo = destinazione(row[3])
        errori = list(controlli(row, gruppo))
        if not errori:
            gruppi[gruppo].append((row, []))
        chiave = (*row[:5], row[15])
        if chiave in viste:
            errori.append((5, "Riga duplicata nella stessa distinta"))
        viste.add(chiave)
        if errori:
            gruppi["errori"].append((row, errori))
    return gruppi


def scrivi_csv(path, righe, kit):
    with NamedTemporaryFile(dir=path.parent, mode="w", newline="", delete=False) as stream:
        temp = Path(stream.name)
    try:
        with temp.open("w", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(["Pag", "Codice Articolo", "", "", "Descrizione",
                             "Um" if kit else "um", "Qtà" if kit else "qtà", "", "N Ordine"])
            for row, _ in righe:
                writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def esporta(rows, templates, nome, data, *, kit=False):
    root = Path(nome) if kit else Path(".")
    for gruppo, righe in raggruppa(rows).items():
        print(f"{nome} - {gruppo}: {len(righe)} righe", flush=True)
        path = root / "COMPOSIZIONE_DISTINTE" / f"{nome}_Distinta_Articoli_Posizioni_{gruppo}.xlsx"
        nav = root / "NAVISION" / f"{nome}_{LUOGHI[gruppo][2]}_{gruppo}.csv"
        if not righe or gruppo == "errori":
            nav.unlink(missing_ok=True)
            path.with_suffix(".pdf").unlink(missing_ok=True)
        if not righe:
            path.unlink(missing_ok=True)
            continue
        book = templates.new_model()
        try:
            sheet = book.active
            sheet["F1"], sheet["F2"] = nome, data
            for index, (row, errori) in enumerate(righe, 4):
                for col, value in enumerate(row, 1):
                    sheet.cell(index, col).value = value
                for col, testo in errori:
                    cell = sheet.cell(index, col)
                    if cell.comment:
                        testo = cell.comment.text + "\n" + testo
                    cell.comment = Comment(testo, "GeneratoreDistinta_UTE")
            save_workbook_atomic(book, path)
            if gruppo != "errori":
                create_pdf(str(path), sheet)
                scrivi_csv(nav, righe, kit)
        finally:
            book.close()
