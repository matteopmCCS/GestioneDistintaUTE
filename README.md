# Generatore distinta UTE

Il programma richiede Windows e Microsoft Excel installato per il ricalcolo via COM. La distinta di lavoro deve chiamarsi `CCS_Distinta articoli Posizioni.xlsx`.

## Avvio

Su Windows avviare [GeneratoreDistinta_UTE.exe](./GeneratoreDistinta_UTE.exe) con un doppio clic. È possibile scegliere la distinta anche se si trova in una cartella diversa dall’eseguibile.

### Avvio dai sorgenti

Da PowerShell nella cartella del progetto, con Python 3.11 o 3.12:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

Con **Sfoglia…** scegliere il file oppure inserire la cartella nel campo del percorso. Il programma controlla la presenza della distinta ogni due secondi e abilita **Avvia elaborazione** se la trova. Durante l'elaborazione mostra fase, tempo e messaggi. Salva i risultati accanto alla distinta. Usare una copia di lavoro perché Excel aggiorna e salva il file.

Con **Cambia cartella…** scegliere una cartella contenente entrambi i modelli UTE.

- `Modello_Distinta_Posizioni.xlsx` per macchina e kit
- `Commessa_Distinta_Articoli_Posizioni_Template.xlsx` per i report delle modifiche

La cartella predefinita è `\\ccesrv00\Progettazione Elettrica\Commesse\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA`. Il programma verifica entrambi i modelli prima di aprire Excel. La tabella `LUOGHI` in `template_paths.py` è inclusa nell'eseguibile e vale per macchina e kit. Il programma ignora eventuali file `luoghi.json` esterni. Per modificare i codici Navision occorre aggiornare la tabella e ricompilare l'eseguibile. Le preferenze si trovano in `%LOCALAPPDATA%\GeneratoreDistinta_UTE\percorsi.json`.

Da console, `python main.py --console` usa la cartella corrente e i modelli aziendali. È possibile aggiungere il percorso del file o della cartella come argomento.

## Risultati e registri

Le sette fasi UTE restano nello stesso ordine. Dopo il ricalcolo Excel vengono generati i file XLSX, PDF e CSV, confrontati gli storici e controllati i colori prima per la macchina e poi per i kit. Restano le cartelle `COMPOSIZIONE_DISTINTE`, `NAVISION` e quelle dei kit.

La macchina usa `STORICO_DISTINTE_MACCHINA`. Ogni kit usa `STORICO_DISTINTE_KIT` all’interno della propria cartella. Il primo salvataggio archivia la versione `_0.xlsx`. Il report viene creato alla prima modifica rilevata. In quel momento il programma archivia `_1.xlsx` e compila il foglio `1` predisposto nel template, mantenendo il foglio `0`. Dalla versione `_2` il programma aggiunge un nuovo foglio a partire dalla struttura del foglio `1` e lo numera come lo storico. Gli storici esistenti proseguono dall'ultima versione disponibile. La vecchia cartella `STORICO_DISTINTE` viene rinominata se la nuova non esiste ancora. Se esistono entrambe, il programma cerca l'ultima versione in tutte e due e salva le successive nella nuova.

L'ottava fase archivia la distinta completa in `STORICO` a partire dalla versione `_0`. I due registri UTF-8 vengono aggiornati in coda accanto alla distinta.

- `LogElaborazione.log` riporta avvio, percorsi, fasi, messaggi, esito, eventuali errori e durata. Se presente, il vecchio `Elaborazione_distinta.log` viene rinominato al primo utilizzo.
- `LogModifiche.log` riporta data e ora, prima esecuzione, assenza di modifiche o versioni confrontate. Per le variazioni riporta macchina o kit, SEF o articolo, riga Excel, colonna e valori prima e dopo. Riconosce gli spostamenti univoci anche con cambio pagina del SEF e indica le righe aggiunte o rimosse.

Come in UTM il confronto considera le intestazioni alla riga 3 e i dati dalla riga 4, ignorando righe vuote e metadati iniziali. A parità di contenuto e ordine non viene duplicata la versione. Un semplice riordino crea una versione con la dicitura `Nessuna modifica rilevata`.

## Kit rimossi e righe duplicate

Quando un kit scompare dalla distinta generale, il programma confronta l'ultima versione del kit con una distinta vuota. Aggiunge un foglio con le righe rimosse in rosso e archivia la versione vuota in `STORICO_DISTINTE_KIT`. I file già esportati restano nella cartella del kit. Le esecuzioni successive senza quel kit non ripetono la rimozione. Se il kit ricompare, i componenti risultano aggiunti.

Per la macchina e per ciascun kit, dalla seconda occorrenza della stessa combinazione di pagina, Nome (SEF), funzione, luogo e codice articolo, la riga compare nel rispettivo file `*_errori.xlsx`. Un commento sul codice articolo segnala il duplicato, anche quando le quantità differiscono. La segnalazione non elimina le righe dagli altri file esportati.

## Test ed eseguibile Windows

I test generano file temporanei e simulano il ricalcolo COM. Con l'ambiente virtuale attivo:

```powershell
python -m unittest -v
python -m pip install -r requirements-build.txt
python -m PyInstaller --noconfirm main.spec
```

La compilazione produce `dist\GeneratoreDistinta_UTE.exe`. Per aggiornare la copia distribuita, copiarla nella cartella principale del progetto.
