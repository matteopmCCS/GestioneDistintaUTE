# GeneratoreDistinta — copia ottimizzata

Questa cartella è una copia modificata del progetto originale. Il file Excel di ingresso è incluso; l'originale e lo ZIP non sono stati modificati.

L'avvio apre un'interfaccia grafica con la cartella di lavoro, sette fasi, avanzamento, messaggi dettagliati e gli eventuali errori.

## Requisiti aziendali

- Windows con Microsoft Excel installato: `main.py` usa Excel via COM per aggiornare i valori calcolati nel workbook.
- Accesso alla condivisione `\\ccesrv00\Progettazione Elettrica\Commesse\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA`.

## Avvio

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python main.py
```

Eseguire da questa cartella con una copia di lavoro della distinta. Il processo produce file e cartelle accanto al workbook.

Per ricreare l'eseguibile grafico, installare `requirements-build.txt` e lanciare `pyinstaller --noconfirm main.spec`. Lasciare il workbook accanto a `GeneratoreDistinta.exe`; i modelli restano sulla condivisione aziendale.

## Modifiche applicate

- lettura Excel in streaming e chiusura esplicita del workbook;
- ricerca dello storico limitata a file `.xlsx` versionati e selezione della versione numerica maggiore;
- validazione sicura di codici e quantità non numerici;
- salvataggio XLSX tramite file temporaneo e sostituzione a completamento;
- CSV scritto prima in un file temporaneo e rimosso quando non contiene righe dati;
- avvio sotto `main()` e chiusura garantita dell'istanza Excel;
- automazione Excel tramite COM diretto, limitata all'apertura/salvataggio necessario e senza caricare l'intero livello XLWings;
- cache della distinta sorgente, invalidata automaticamente quando il workbook cambia;
- indici per i confronti con lo storico, mantenendo ordine e gestione delle righe duplicate;
- riuso del workbook generato in memoria per il controllo di righe vuote;
- utility duplicate raccolte in `utility.py`; `utility2.py` resta come shim per compatibilità.

## Suddivisione per luogo

Le distinte standard e kit ricavano il luogo dalla colonna D. Un codice composto come `M03.E` o `M03.E.1` confluisce nella distinta `M03`. La colonna D dei file esportati mantiene il valore completo. La stessa regola si applica ai codici già presenti nelle vecchie distinte, come `BM` e `C2.I`.

Lo XLSX e il PDF usano il suffisso del luogo (ad esempio `_M03.xlsx` e `_M03.pdf`). Il CSV per Navision si chiama `<commessa o kit>_<luogo>.csv`. Il foglio degli errori continua a essere esportato in un XLSX dedicato.

A fine generazione, le esportazioni della stessa commessa o dello stesso kit che non sono più prodotte vengono spostate nelle rispettive sottocartelle `OLD`.
