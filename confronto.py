"""Confronto delle posizioni e compilazione del foglio modifiche UTE."""
from collections import defaultdict, deque

from openpyxl.styles import Font, PatternFill

from esportazione import numero
from storico_distinta import open_change_report, finish_change_report


VERDE, ROSSO, GIALLO, ARANCIO = (
    PatternFill("solid", fgColor=color)
    for color in ("008FBC8F", "00FF0000", "00FFFF99", "00FF9900")
)
NERO = Font(color="00000000")


def valore(text):
    number = numero(text)
    return text if number is None else number


def posizione(row):
    return (*row[:5], row[15])


def firma(row):
    return posizione(row), valore(row[9]), valore(row[10]), row[12]


def differenze(prima, dopo):
    # Abbina prima tutte le occorrenze invariate, anche se riordinate.
    esatte = defaultdict(deque)
    for i, row in enumerate(prima):
        esatte[firma(row)].append(i)
    usate = set()
    nuove = []
    for row in dopo:
        candidati = esatte.get(firma(row))
        if candidati:
            usate.add(candidati.popleft())
        else:
            nuove.append(row)

    residue = defaultdict(deque)
    for i, row in enumerate(prima):
        if i not in usate:
            residue[posizione(row)].append(i)
    for row in nuove:
        candidati = residue.get(posizione(row))
        if candidati:
            i = candidati.popleft()
            usate.add(i)
            yield prima[i], row
        else:
            yield None, row
    for i, row in enumerate(prima):
        if i not in usate:
            yield row, None


def evidenzia(cell, colore):
    cell.fill = colore
    cell.font = NERO


def scrivi(sheet, index, old, new):
    for col, value in enumerate(new or old, 1):
        cell = sheet.cell(index, col)
        cell.value = value
        if old is None or new is None:
            evidenzia(cell, VERDE if new else ROSSO)
    if old is None or new is None:
        return
    for col in (10, 11):
        a, b = old[col - 1], new[col - 1]
        if valore(a) == valore(b):
            continue
        cell = sheet.cell(index, col)
        cell.value = f"{b} ({a})" if a else b
        x, y = numero(a), numero(b)
        if x is None or y is None:
            evidenzia(cell, GIALLO)
        else:
            evidenzia(cell, VERDE if y > x else ROSSO)
    if old[12] != new[12]:
        evidenzia(sheet.cell(index, 13), ARANCIO)


def aggiorna(prima, dopo, nome, data, source, destination, report, templates, version):
    cambi = differenze(prima, dopo)
    primo = next(cambi, None)
    if primo is None:
        return
    book, sheet = open_change_report(report, templates, version)
    try:
        sheet["F1"], sheet["F2"] = nome, data
        scrivi(sheet, 4, *primo)
        for index, pair in enumerate(cambi, 5):
            scrivi(sheet, index, *pair)
    except BaseException:
        book.close()
        raise
    finish_change_report(source, destination, book, sheet, report, templates, version, True)
