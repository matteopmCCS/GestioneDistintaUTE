"""Ripristino degli storici UTE in caso di errore durante l'elaborazione."""
from contextlib import contextmanager, ExitStack
from contextvars import ContextVar
from pathlib import Path
import os
import shutil
from tempfile import TemporaryDirectory


_attiva = ContextVar("archiviazione", default=None)


@contextmanager
def archiviazione():
    with TemporaryDirectory() as work, ExitStack() as rollback:
        token = _attiva.set((Path(work), rollback, set()))
        try:
            yield
            rollback.pop_all()
        finally:
            _attiva.reset(token)


def nuova_versione(path):
    # Registrare solo dopo la creazione esclusiva, mai prima.
    if _attiva.get():
        _, rollback, _ = _attiva.get()
        rollback.callback(Path(path).unlink, missing_ok=True)


def report_aggiornato(path):
    return not _attiva.get() or Path(path).resolve() in _attiva.get()[2]


def _ripristina(backup, path):
    with TemporaryDirectory(dir=path.parent) as temp:
        copia = Path(temp) / path.name
        shutil.copyfile(backup, copia)
        os.replace(copia, path)


@contextmanager
def sostituzione(path):
    """Conserva una sola copia dei report che cambiano durante questa esecuzione."""
    if not _attiva.get():
        yield
        return
    work, rollback, files = _attiva.get()
    path = Path(path).resolve()
    if path in files:
        yield
        return
    backup = work / str(len(files))
    if path.exists():
        shutil.copyfile(path, backup)
    yield
    files.add(path)
    if backup.exists():
        rollback.callback(_ripristina, backup, path)
    else:
        nuova_versione(path)
